VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmShowConsultaMovim 
   Caption         =   "Consulta de Movimientos"
   ClientHeight    =   10155
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12210
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   10155
   ScaleWidth      =   12210
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   3570
      Left            =   10920
      TabIndex        =   28
      Top             =   2160
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   6297
      Custom          =   $"frmShowConsultaMovim.frx":0000
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1100
      ControlHeigth   =   550
      ControlSeparator=   50
   End
   Begin VB.Frame fraMovim 
      Height          =   7965
      Left            =   15
      TabIndex        =   29
      Top             =   2085
      Width           =   10905
      Begin VB.TextBox txtTotalCargosSoles 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2910
         TabIndex        =   33
         Top             =   7440
         Width           =   1140
      End
      Begin VB.TextBox txtTotalAbonosSoles 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   5145
         TabIndex        =   32
         Top             =   7440
         Width           =   1140
      End
      Begin VB.TextBox txtTotalCargosDolares 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   7410
         TabIndex        =   31
         Top             =   7440
         Width           =   1140
      End
      Begin VB.TextBox txtTotalAbonosDolares 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   9630
         TabIndex        =   30
         Top             =   7440
         Width           =   1140
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   7095
         Left            =   90
         TabIndex        =   34
         Top             =   210
         Width           =   10680
         _ExtentX        =   18838
         _ExtentY        =   12515
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         Options         =   8
         RecordsetType   =   1
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "frmShowConsultaMovim.frx":01D9
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   4
         Column(1)       =   "frmShowConsultaMovim.frx":052B
         Column(2)       =   "frmShowConsultaMovim.frx":05F3
         Column(3)       =   "frmShowConsultaMovim.frx":0697
         Column(4)       =   "frmShowConsultaMovim.frx":073B
         FormatStylesCount=   8
         FormatStyle(1)  =   "frmShowConsultaMovim.frx":0817
         FormatStyle(2)  =   "frmShowConsultaMovim.frx":094F
         FormatStyle(3)  =   "frmShowConsultaMovim.frx":09FF
         FormatStyle(4)  =   "frmShowConsultaMovim.frx":0AB3
         FormatStyle(5)  =   "frmShowConsultaMovim.frx":0B8B
         FormatStyle(6)  =   "frmShowConsultaMovim.frx":0C43
         FormatStyle(7)  =   "frmShowConsultaMovim.frx":0D23
         FormatStyle(8)  =   "frmShowConsultaMovim.frx":11DB
         ImageCount      =   1
         ImagePicture(1) =   "frmShowConsultaMovim.frx":1627
         PrinterProperties=   "frmShowConsultaMovim.frx":1979
      End
      Begin VB.Label Label12 
         Caption         =   "Total Cargos Soles"
         Height          =   390
         Left            =   1860
         TabIndex        =   38
         Top             =   7425
         Width           =   930
      End
      Begin VB.Label Label13 
         Caption         =   "Total Abonos Soles"
         Height          =   495
         Left            =   4095
         TabIndex        =   37
         Top             =   7425
         Width           =   990
      End
      Begin VB.Label Label14 
         Caption         =   "Total Cargos USD"
         Height          =   420
         Left            =   6360
         TabIndex        =   36
         Top             =   7425
         Width           =   975
      End
      Begin VB.Label Label15 
         Caption         =   "Total Abonos USD"
         Height          =   375
         Left            =   8625
         TabIndex        =   35
         Top             =   7425
         Width           =   975
      End
   End
   Begin VB.Frame fraDatos 
      Caption         =   "Argumentos de Búsqueda"
      Height          =   2100
      Left            =   15
      TabIndex        =   0
      Top             =   0
      Width           =   12045
      Begin VB.OptionButton Option2 
         Caption         =   "Subdiario"
         Height          =   345
         Left            =   105
         TabIndex        =   22
         Top             =   270
         Value           =   -1  'True
         Width           =   1440
      End
      Begin VB.TextBox txtNum_Importacion 
         Height          =   285
         Left            =   7755
         TabIndex        =   21
         Top             =   720
         Width           =   1320
      End
      Begin VB.OptionButton optImportacion 
         Caption         =   "Número de Importación"
         Height          =   540
         Left            =   6330
         TabIndex        =   20
         Top             =   630
         Width           =   1425
      End
      Begin VB.OptionButton OptFecha 
         Caption         =   "Rango Fecha Asientos"
         Height          =   540
         Left            =   6315
         TabIndex        =   19
         Top             =   180
         Width           =   1425
      End
      Begin VB.TextBox TxtNum_Registro 
         Height          =   285
         Left            =   4005
         TabIndex        =   18
         Top             =   705
         Width           =   645
      End
      Begin VB.TextBox TxtCod_TipoDiario 
         Height          =   285
         Left            =   1575
         TabIndex        =   17
         Top             =   285
         Width           =   495
      End
      Begin VB.TextBox TxtDes_TipoDiario 
         Height          =   285
         Left            =   2175
         TabIndex        =   16
         Top             =   300
         Width           =   3855
      End
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1575
         MaxLength       =   4
         TabIndex        =   15
         Top             =   690
         Width           =   540
      End
      Begin VB.TextBox txtPeriodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2190
         MaxLength       =   2
         TabIndex        =   14
         Top             =   690
         Width           =   360
      End
      Begin VB.Frame fraFiltroAnalisis 
         Caption         =   "Filtrar por"
         Height          =   795
         Left            =   105
         TabIndex        =   5
         Top             =   1845
         Visible         =   0   'False
         Width           =   10545
         Begin VB.TextBox txtRuc 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   1455
            MaxLength       =   11
            TabIndex        =   10
            Top             =   270
            Width           =   1650
         End
         Begin VB.TextBox txtCod_Anexo 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   5670
            MaxLength       =   4
            TabIndex        =   9
            Top             =   315
            Width           =   600
         End
         Begin VB.TextBox txtDes_Anexo 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   6315
            MaxLength       =   30
            TabIndex        =   8
            Top             =   315
            Width           =   4110
         End
         Begin VB.TextBox txtDes_TipAne 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   4170
            MaxLength       =   30
            TabIndex        =   7
            Text            =   "PROVEEDOR"
            Top             =   300
            Width           =   855
         End
         Begin VB.TextBox txtCod_TipAne 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   3735
            MaxLength       =   2
            TabIndex        =   6
            Text            =   "P"
            Top             =   300
            Width           =   360
         End
         Begin VB.Label lblAnexo 
            Caption         =   "Anexo :"
            Height          =   195
            Left            =   5115
            TabIndex        =   13
            Tag             =   "Anexo"
            Top             =   315
            Width           =   555
         End
         Begin VB.Label Label8 
            Caption         =   "Tipo Anexo :"
            Height          =   420
            Left            =   3210
            TabIndex        =   12
            Tag             =   "Anexo Type"
            Top             =   285
            Width           =   600
         End
         Begin VB.Label Label3 
            Caption         =   "Cod.Análisis"
            Height          =   300
            Left            =   285
            TabIndex        =   11
            Tag             =   "Anexo Type"
            Top             =   315
            Width           =   1050
         End
      End
      Begin VB.Frame fraFiltroCuenta 
         Caption         =   "Filtrar por "
         Height          =   690
         Left            =   360
         TabIndex        =   1
         Top             =   1035
         Visible         =   0   'False
         Width           =   8055
         Begin VB.TextBox txtDes_Cuenta 
            Height          =   285
            Left            =   2685
            TabIndex        =   3
            Top             =   225
            Width           =   5145
         End
         Begin VB.TextBox txtCuenta 
            Height          =   285
            Left            =   1305
            TabIndex        =   2
            Top             =   225
            Width           =   1290
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Cuenta"
            Height          =   195
            Left            =   135
            TabIndex        =   4
            Top             =   270
            Width           =   510
         End
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   495
         Left            =   10680
         TabIndex        =   23
         Top             =   330
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1200
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin MSComCtl2.DTPicker DTPFechaIni 
         Height          =   300
         Left            =   7755
         TabIndex        =   24
         Top             =   285
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   529
         _Version        =   393216
         Format          =   94437377
         CurrentDate     =   38325
      End
      Begin MSComCtl2.DTPicker DTPFechaFin 
         Height          =   300
         Left            =   9165
         TabIndex        =   25
         Top             =   285
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   529
         _Version        =   393216
         Format          =   94437377
         CurrentDate     =   38325
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Nro Asiento"
         Height          =   195
         Left            =   3015
         TabIndex        =   27
         Top             =   765
         Width           =   825
      End
      Begin VB.Label Label1 
         Caption         =   "Año / Período:"
         Height          =   210
         Left            =   390
         TabIndex        =   26
         Tag             =   "Document Type"
         Top             =   720
         Width           =   1230
      End
   End
End
Attribute VB_Name = "frmShowConsultaMovim"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public oParent As Object
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public sCod_Sucursal As String
Public sCalendarioAjuste As String
Dim strSQL As String
Dim rstAux As ADODB.Recordset
Public sOpcion  As String
Public sCod_TipoOri As String
Public sNum_Corre As String
Public sCod_CenCosto As String

Private Sub Form_Load()
    TxtAno = sAnoContableVigente
    TxtPeriodo = sPeriodoContableVigente

    sOpcion = "1"
    sCalendarioAjuste = "C"
    Me.FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
    
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "CONSULTAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            
            Load frmCN_Movimientos
            frmCN_Movimientos.sCod_Empresa = vemp
            frmCN_Movimientos.sCod_Sucursal = sCod_Sucursal
            frmCN_Movimientos.TxtCod_SubDiario = GridEX1.Value(GridEX1.Columns("COD_TIPODIARIO").Index)
            frmCN_Movimientos.TxtDes_SubDiario = GridEX1.Value(GridEX1.Columns("DES_TIPODIARIO").Index)
            frmCN_Movimientos.TxtAno = GridEX1.Value(GridEX1.Columns("ANO").Index)
            frmCN_Movimientos.TxtPeriodo = GridEX1.Value(GridEX1.Columns("PERIODO").Index)
            frmCN_Movimientos.TxtNum_Registro = GridEX1.Value(GridEX1.Columns("NUM_REGISTRO").Index)
            frmCN_Movimientos.DTPFecha = GridEX1.Value(GridEX1.Columns("FEC_TRANSACCION").Index)
            frmCN_Movimientos.txtTipo_Cambio = GridEX1.Value(GridEX1.Columns("TIPO_CAMBIO").Index)
            frmCN_Movimientos.txtTipo_Cambio_Otros = GridEX1.Value(GridEX1.Columns("TIPO_CAMBIO_OTROS").Index)
            frmCN_Movimientos.txtCod_Moneda = GridEX1.Value(GridEX1.Columns("COD_MONEDA_DEFAULT").Index)
            frmCN_Movimientos.txtNom_Moneda = GridEX1.Value(GridEX1.Columns("NOM_MONEDA").Index)
            frmCN_Movimientos.txtGlosa = GridEX1.Value(GridEX1.Columns("GLOSA").Index)
            frmCN_Movimientos.txtCod_UsuarioCreacion = GridEX1.Value(GridEX1.Columns("COD_USUARIO_ULTMOD").Index)
            frmCN_Movimientos.txtCod_Estación = GridEX1.Value(GridEX1.Columns("COD_ESTACION_ULTMOD").Index)
            frmCN_Movimientos.dtpFechaCreacion = GridEX1.Value(GridEX1.Columns("FEC_ULTMODIFICACION").Index)
            
            frmCN_Movimientos.bRegistroAdicionado = True
            frmCN_Movimientos.dNum_Transaccion = GridEX1.Value(GridEX1.Columns("num_transaccion").Index)
            frmCN_Movimientos.dNum_Registro = frmCN_Movimientos.TxtNum_Registro
            frmCN_Movimientos.sCod_TipoDiario = frmCN_Movimientos.TxtCod_SubDiario
            frmCN_Movimientos.sAno_Registro = frmCN_Movimientos.TxtAno
            frmCN_Movimientos.sPeriodo_Registro = frmCN_Movimientos.TxtPeriodo
            frmCN_Movimientos.sCalendarioAjuste = sCalendarioAjuste
            frmCN_Movimientos.sAno_Registro = frmCN_Movimientos.TxtAno
            frmCN_Movimientos.sPeriodo_Registro = frmCN_Movimientos.TxtPeriodo
            
            frmCN_Movimientos.fraDatosPrincipales.Enabled = False
            Set frmCN_Movimientos.oParent = Me
            frmCN_Movimientos.sACCION = ""
            frmCN_Movimientos.fraDatos.Enabled = False
            frmCN_Movimientos.FunctButt1.ChangeProperty "ENABLED", 0, False
            frmCN_Movimientos.FunctButt1.ChangeProperty "ENABLED", 1, False
            frmCN_Movimientos.FunctButt1.ChangeProperty "ENABLED", 2, False
            
            frmCN_Movimientos.FunctButt1.ChangeProperty "ENABLED", 4, False
            frmCN_Movimientos.FunctButt1.ChangeProperty "ENABLED", 5, False
            frmCN_Movimientos.FunctButt1.ChangeProperty "ENABLED", 6, False
            
            frmCN_Movimientos.Buscar
            frmCN_Movimientos.Show vbModal
            Set frmCN_Movimientos = Nothing
        Case "IMPRIMIR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Imprimir
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Buscar
End Sub


Public Function Buscar() As Boolean
On Error GoTo errores
Dim sSQL As String
Dim vBookmark As Variant
sSQL = "CN_MUESTRA_MOVIMIENTOS '$','$','$',$,'$','$','$','$','$','$','$','$'"
sSQL = VBsprintf(sSQL, TxtCod_TipoDiario.Text, TxtAno.Text, TxtPeriodo.Text, Val(TxtNum_Registro.Text), txtNum_Importacion.Text, sOpcion, txtCuenta.Text, txtRuc.Text, sCod_CenCosto, "", "", vusu)

vBookmark = GridEX1.Row
GridEX1.ClearFields

txtTotalCargosSoles.Text = 0
txtTotalAbonosSoles.Text = 0
txtTotalCargosDolares.Text = 0
txtTotalAbonosDolares.Text = 0

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

GridEX1.Row = vBookmark

'If GridEX1.RowCount > 0 Then
'    txtDebe = Format(GridEX1.Value(GridEX1.Columns("TOTAL_DEBE").Index), "###,##0.00")
'    txtHaber = Format(GridEX1.Value(GridEX1.Columns("TOTAL_HABER").Index), "###,##0.00")
'End If

'GridEX1.Columns("IMPORTE").Format = "###,##0.00"

GridEX1.Columns("COD_TIPODIARIO").Visible = False
GridEX1.Columns("DES_TIPODIARIO").Visible = False
GridEX1.Columns("ANO").Visible = False
GridEX1.Columns("PERIODO").Visible = False
GridEX1.Columns("NUM_REGISTRO").Width = 585
GridEX1.Columns("FEC_TRANSACCION").Width = 1020
GridEX1.Columns("NUM_COMPROBANTE").Width = 945
GridEX1.Columns("COD_MONEDA_DEFAULT").Width = 465
GridEX1.Columns("NOM_MONEDA").Width = 690
GridEX1.Columns("GLOSA").Width = 930
GridEX1.Columns("FLG_STATUS_CUADRE").Width = 390
GridEX1.Columns("TIPO_CAMBIO").Width = 705

GridEX1.ContinuousScroll = True

If GridEX1.RowCount > 0 Then
    txtTotalCargosSoles.Text = GridEX1.Value(GridEX1.Columns("TOT_DEBE_SOLES").Index)
    txtTotalAbonosSoles.Text = GridEX1.Value(GridEX1.Columns("TOT_HABER_SOLES").Index)
    txtTotalCargosDolares.Text = GridEX1.Value(GridEX1.Columns("TOT_DEBE_DOLARES").Index)
    txtTotalAbonosDolares.Text = GridEX1.Value(GridEX1.Columns("TOT_HABER_DOLARES").Index)
End If

GridEX1.FrozenColumns = 2
Exit Function

errores:
    errores err.Number
End Function

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
Cancel = True
End Sub

Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    Dim ocol As JSColumn
    Dim oRow As JSRowData
    Dim vCurrentRow As Variant
    Dim oRowGroup As JSRowData
    Dim sProveedor As String
    
    If GridEX1.Row <> 0 Then
        Set oRow = GridEX1.GetRowData(GridEX1.Row)
    End If
End Sub

Private Sub OptFecha_Click()
    sOpcion = "2"
End Sub

Private Sub Option1_Click()
    sOpcion = "3"
    txtNum_Importacion.SetFocus
End Sub

Private Sub optImportacion_Click()
    sOpcion = "3"
End Sub

Private Sub TxtCod_TipoDiario_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_SubDiario("1")
End If
End Sub


Private Sub TxtDes_TipoDiario_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_SubDiario("2")
End If
End Sub

Sub Busca_SubDiario(Tipo As String)
Dim oTipo As New frmBusqGeneral3
Dim iCol As Long

Set oTipo.oParent = Me

If Tipo = "1" Then
    strSQL = "SELECT cod_tipodiario as Codigo, Des_TipoDiario as Descripcion, flg_canjefacturasporpagarconletras as Flg from cn_tipodiario where cod_tipodiario like '" & Trim(TxtCod_TipoDiario.Text) & "%'"
Else
    strSQL = "SELECT cod_tipodiario as Codigo, Des_TipoDiario as Descripcion, flg_canjefacturasporpagarconletras as Flg from cn_tipodiario where des_tipodiario like '%" & Trim(TxtDes_TipoDiario.Text) & "%'"
End If
With oTipo
    Set .oParent = Me
    .sQuery = strSQL
    .CARGAR_DATOS
    .Caption = "Selccionar SubDiario"
    Codigo = ".."
    Set rstAux = .gexLista.ADORecordset
    
    .gexLista.Columns("Codigo").Width = 700
    .gexLista.Columns("Descripcion").Width = 5000

'    For iCol = 3 To .gexLista.Columns.count
'        .gexLista.Columns(iCol).Visible = False
'    Next iCol
    
    If rstAux.RecordCount = 1 Then
        Codigo = Trim(rstAux!Codigo)
        Descripcion = Trim(rstAux!Descripcion)
    End If
    
    If rstAux.RecordCount > 1 Then .Show vbModal
    
    If Codigo <> "" And rstAux.RecordCount > 0 Then
        TxtCod_TipoDiario = Codigo
        TxtDes_TipoDiario = Descripcion
        TxtAno.SetFocus
    End If
End With

Codigo = "": Descripcion = ""
Unload oTipo
Set oTipo = Nothing
rstAux.Close
Set rstAux = Nothing
End Sub

Private Sub TxtAno_GotFocus()
SelectionText TxtAno
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub


Private Sub TxtNum_Registro_GotFocus()
    SelectionText TxtNum_Registro
End Sub

Private Sub txtNum_Registro_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        FunctButt2.SetFocus
    End If
End Sub

Private Sub TxtPeriodo_Gotfocus()
    SelectionText TxtPeriodo
End Sub

Private Sub txtPeriodo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        TxtPeriodo = StrZero(TxtPeriodo, 2)
        TxtNum_Registro.SetFocus
    End If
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

Private Sub TxtNum_Importacion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Len(RTrim(txtNum_Importacion)) = 2 Then
        txtNum_Importacion.Text = StrZero(RTrim(txtNum_Importacion), 5)
    Else
        txtNum_Importacion.Text = StrZero(RTrim(txtNum_Importacion), 8)
    End If
    
    FunctButt2.SetFocus
End If
End Sub


Private Sub Generar()
On Error GoTo errx
Dim sSQL As String

sSQL = "cn_genera_movim_detalle '01' , '01' ,'" & GridEX1.Value(GridEX1.Columns("COD_TIPODIARIO").Index) & "','" & GridEX1.Value(GridEX1.Columns("ANO").Index) & "','" & GridEX1.Value(GridEX1.Columns("periodo").Index) & "'," & CStr(GridEX1.Value(GridEX1.Columns("registro").Index)) & ""
Call ExecuteSQL(cCONNECT, sSQL)

Aviso "Información Generada Satisfactoriamente", 2

Exit Sub
errx:
    errores err.Number
End Sub

Private Sub Revertir()
On Error GoTo errx
Dim sSQL As String

sSQL = "cn_revierte_movim_detalle '01','01','" & GridEX1.Value(GridEX1.Columns("COD_TIPODIARIO").Index) & "','" & GridEX1.Value(GridEX1.Columns("ANO").Index) & "','" & GridEX1.Value(GridEX1.Columns("periodo").Index) & "'," & CStr(GridEX1.Value(GridEX1.Columns("registro").Index)) & ""
Call ExecuteSQL(cCONNECT, sSQL)

Aviso "Información Revertida Satisfactoriamente", 2

Exit Sub
errx:
    errores err.Number
End Sub

Private Sub txtCuenta_GotFocus()
    SelectionText txtCuenta
End Sub

Private Sub txtCuenta_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 40 Then
      txtDes_Cuenta.SetFocus
End If
End Sub

Private Sub txtCuenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn And txtCuenta <> "" Then
        If RTrim(txtCuenta.Text) = "" Then
            BUSCA_CUENTACONTABLE 3
        Else
            BUSCA_CUENTACONTABLE 1
        End If
    Else
        If KeyAscii = vbKeyReturn Then
            FunctButt2.SetFocus
        End If
    End If
    
End Sub

Private Sub BUSCA_CUENTACONTABLE(Tipo As Integer)
On Error GoTo errx
Dim strSQL  As String

    Select Case Tipo
    Case 1:
        strSQL = "SELECT COD_CTACONT as 'Código', DES_CTACONT as 'Descripción' " & _
                 "FROM CN_PLANCONTABLE WHERE ANO = '" & TxtAno & "' AND  COD_CTACONT like '" & Trim(txtCuenta.Text) & "%' ORDER BY COD_CTACONT"
                
    Case 2, 3:
            strSQL = "SELECT COD_CTACONT AS 'Código', " & _
            " DES_CTACONT as 'Descripción' " & _
            "FROM CN_PLANCONTABLE " & _
            "WHERE ANO = '" & TxtAno & "' AND  DES_CTACONT LIKE '%" & Trim(Me.txtDes_Cuenta.Text) _
            & "%' AND DATALENGTH(RTRIM(COD_CTACONT )) = 8 ORDER BY 2"
    End Select
    
    With frmBusqGeneral3
        .Caption = "Buscar Cuenta"
        .sQuery = strSQL
        .CARGAR_DATOS
        Set .oParent = Me
        
        .gexLista.Columns("Código").Caption = "Código"
        .gexLista.Columns("Descripción").Caption = "Desc. Cuenta"
        
        .gexLista.Columns("Descripción").Width = 4800
                
        If .gexLista.RowCount > 1 Then
            .Show vbModal
        Else
            Codigo = .gexLista.Value(.gexLista.Columns("Código").Index)
            Descripcion = .gexLista.Value(.gexLista.Columns("Descripción").Index)
        End If
        
        If .gexLista.RowCount > 0 And Not .bCancel Then
            txtCuenta = Codigo
            txtDes_Cuenta = Descripcion
            FunctButt2.SetFocus
            Codigo = "": Descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    
Exit Sub
errx:
    errores err.Number
End Sub

Private Sub Imprimir()
    If MsgBox("Imprimir en Microsoft Excel?", vbYesNo + vbQuestion, "Imprimir Voucher") = vbYes Then
        ImprimirExcel
    Else
        ImprimirOpenOffice
    End If
End Sub

Private Sub ImprimirExcel()
On Error GoTo errReporte
Dim oo As Object
Dim Ruta As String
Dim sModoEjecutarTransaccion As String
Dim strSQL As String
Dim sEmpresa  As String
    
    sEmpresa = DevuelveCampo("SELECT Des_Empresa From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'", cCONNECT)
    
    Ruta = vRuta & "\RptVoucherContabilidadNew.XLT"
    Set oo = CreateObject("excel.application")
    oo.workbooks.Open Ruta
    oo.Visible = False
    oo.DisplayAlerts = False
    oo.run "Reporte", cCONNECT, GridEX1.Value(GridEX1.Columns("NUM_TRANSACCION").Index), sEmpresa
    Set oo = Nothing
Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Voucher Finanzas"
End Sub

Private Sub ImprimirOpenOffice()
On Error GoTo errReporte
Dim oo As Object
Dim Ruta As String
Dim sModoEjecutarTransaccion As String
Dim strSQL As String

Dim sEmpresa  As String
sEmpresa = DevuelveCampo("SELECT Des_Empresa From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'", cCONNECT)

Ruta = vRuta & "\RptVoucherContabilidadNew.OTS"
Set oo = CreateObject("ooBusiness.Calc")
oo.OfficeTemplateSheet = Ruta
oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
oo.MacroLibraryName = "Library1"
oo.MacroModuleName = "Module1"
oo.MacroName = "Reporte"
oo.run cCONNECT, GridEX1.Value(GridEX1.Columns("NUM_TRANSACCION").Index), sEmpresa
Set oo = Nothing

Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Voucher Finanzas"
End Sub


