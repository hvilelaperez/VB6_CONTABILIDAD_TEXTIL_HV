VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form FrmCancelaciónMasiva 
   Caption         =   "Cancelación de Letras"
   ClientHeight    =   7890
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   10695
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7890
   ScaleWidth      =   10695
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1380
      Left            =   30
      TabIndex        =   25
      Top             =   2280
      Width           =   8850
      Begin VB.TextBox txtDes_TipDoc 
         Height          =   285
         Left            =   1965
         TabIndex        =   12
         Top             =   975
         Width           =   2415
      End
      Begin VB.TextBox txtDoc_Sunat 
         Height          =   285
         Left            =   1440
         TabIndex        =   11
         Top             =   975
         Width           =   495
      End
      Begin VB.TextBox txtCod_TipAnex 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   27
         Top             =   600
         Width           =   345
      End
      Begin VB.TextBox txtCod_Anxo 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   26
         Top             =   600
         Width           =   705
      End
      Begin VB.TextBox txtDes_Anexo 
         Height          =   285
         Left            =   2790
         TabIndex        =   10
         Top             =   225
         Width           =   4485
      End
      Begin VB.TextBox txtNum_Ruc 
         Height          =   285
         Left            =   1440
         TabIndex        =   9
         Top             =   225
         Width           =   1290
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "Anexo"
         Height          =   195
         Left            =   135
         TabIndex        =   30
         Top             =   660
         Width           =   450
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "R.U.C./ Análisis"
         Height          =   195
         Left            =   135
         TabIndex        =   29
         Top             =   285
         Width           =   1125
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         Caption         =   "Documento"
         Height          =   195
         Left            =   135
         TabIndex        =   28
         Top             =   1035
         Width           =   825
      End
   End
   Begin VB.Frame fraDatos 
      Caption         =   "Argumentos de Búsqueda"
      Height          =   2205
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   8850
      Begin VB.Frame fraDatosPrincipales 
         Height          =   960
         Left            =   135
         TabIndex        =   16
         Top             =   225
         Width           =   7125
         Begin VB.TextBox TxtAno 
            Height          =   285
            Left            =   1050
            TabIndex        =   3
            Top             =   540
            Width           =   735
         End
         Begin VB.TextBox TxtPeriodo 
            Height          =   285
            Left            =   1830
            TabIndex        =   4
            Top             =   540
            Width           =   375
         End
         Begin VB.TextBox TxtDes_SubDiario 
            Height          =   285
            Left            =   1650
            TabIndex        =   2
            Top             =   165
            Width           =   5120
         End
         Begin VB.TextBox TxtCod_SubDiario 
            Height          =   285
            Left            =   1050
            TabIndex        =   1
            Top             =   165
            Width           =   495
         End
         Begin MSComCtl2.DTPicker DTPFecha 
            Height          =   300
            Left            =   5415
            TabIndex        =   5
            Top             =   540
            Width           =   1350
            _ExtentX        =   2381
            _ExtentY        =   529
            _Version        =   393216
            Format          =   123994113
            CurrentDate     =   38325
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Año/Período"
            Height          =   195
            Left            =   75
            TabIndex        =   19
            Top             =   600
            Width           =   930
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Fecha Comprob."
            Height          =   195
            Left            =   4170
            TabIndex        =   18
            Top             =   615
            Width           =   1170
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Sub diario"
            Height          =   195
            Left            =   60
            TabIndex        =   17
            Top             =   210
            Width           =   705
         End
      End
      Begin VB.TextBox txtTipo_Cambio 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   4380
         Locked          =   -1  'True
         TabIndex        =   14
         Top             =   1350
         Width           =   795
      End
      Begin VB.TextBox txtGlosa 
         Height          =   285
         Left            =   1110
         TabIndex        =   8
         Top             =   1755
         Width           =   6165
      End
      Begin VB.TextBox txtCod_Moneda 
         Height          =   285
         Left            =   1110
         TabIndex        =   6
         Top             =   1350
         Width           =   615
      End
      Begin VB.TextBox txtNom_Moneda 
         Height          =   285
         Left            =   1770
         TabIndex        =   7
         Top             =   1350
         Width           =   1635
      End
      Begin VB.TextBox txtTipo_Cambio_Otros 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   6450
         Locked          =   -1  'True
         TabIndex        =   15
         Top             =   1350
         Width           =   825
      End
      Begin VB.Label Label11 
         Caption         =   "T/Cambio Dólares"
         Height          =   480
         Left            =   3570
         TabIndex        =   23
         Top             =   1290
         Width           =   750
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Glosa"
         Height          =   195
         Left            =   165
         TabIndex        =   22
         Top             =   1800
         Width           =   405
      End
      Begin VB.Label Label5 
         Caption         =   "Moneda Principal"
         Height          =   405
         Left            =   150
         TabIndex        =   21
         Top             =   1290
         Width           =   690
      End
      Begin VB.Label Label24 
         Caption         =   "T/Cambio Otra Moneda"
         Height          =   420
         Left            =   5430
         TabIndex        =   20
         Top             =   1290
         Width           =   945
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4065
      Left            =   30
      TabIndex        =   24
      Top             =   3705
      Width           =   10410
      _ExtentX        =   18362
      _ExtentY        =   7170
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmCancelaciónMasiva.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "FrmCancelaciónMasiva.frx":0352
      Column(2)       =   "FrmCancelaciónMasiva.frx":041A
      Column(3)       =   "FrmCancelaciónMasiva.frx":04BE
      Column(4)       =   "FrmCancelaciónMasiva.frx":0562
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmCancelaciónMasiva.frx":063E
      FormatStyle(2)  =   "FrmCancelaciónMasiva.frx":0776
      FormatStyle(3)  =   "FrmCancelaciónMasiva.frx":0826
      FormatStyle(4)  =   "FrmCancelaciónMasiva.frx":08DA
      FormatStyle(5)  =   "FrmCancelaciónMasiva.frx":09B2
      FormatStyle(6)  =   "FrmCancelaciónMasiva.frx":0A6A
      FormatStyle(7)  =   "FrmCancelaciónMasiva.frx":0B4A
      FormatStyle(8)  =   "FrmCancelaciónMasiva.frx":1002
      ImageCount      =   1
      ImagePicture(1) =   "FrmCancelaciónMasiva.frx":144E
      PrinterProperties=   "FrmCancelaciónMasiva.frx":17A0
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   1200
      Left            =   9000
      TabIndex        =   13
      Top             =   105
      Width           =   1305
      _ExtentX        =   2196
      _ExtentY        =   2064
      Custom          =   $"FrmCancelaciónMasiva.frx":1978
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   550
      ControlSeparator=   50
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmCancelaciónMasiva"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public oParent As Object
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim strSQL As String
Dim rstAux As ADODB.Recordset
Dim sCod_tipdoc As String
Dim dNum_Transaccion As Long
Dim sCalendarioAjuste As String
Dim dNum_Registro As Long
Dim sACCION As String

Private Sub Form_Load()
    DTPFecha.Value = Date
    sACCION = "I"
    sCalendarioAjuste = "C"
End Sub

Private Sub DTPFecha_LostFocus()
    txtTipo_Cambio.Text = DevuelveCampo("SELECT TIPO_VENTA FROM CN_TIPOCAMBIO WHERE FECHA = '" & DTPFecha & "'", cCONNECT)
    txtTipo_Cambio_Otros.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_venta('" & DTPFecha.Value & "','EUR" & "')", cCONNECT)
    If Val(txtTipo_Cambio.Text) = 0 Then
        Aviso "No existe tipo de Cambio registrado para la Fecha " & DTPFecha.Value, 1
        DTPFecha.SetFocus
    End If
End Sub

Private Sub DTPFecha_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)
    If KeyCode = vbKeyReturn Then
        txtCod_Moneda.SetFocus
    End If
End Sub

Private Sub DTPFecha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        txtCod_Moneda.SetFocus
    End If
End Sub

Private Sub txtAno_GotFocus()
    SelectionText TxtAno
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        SendKeys "{TAB}"
    End If
End Sub

Private Sub GRABAR_MOVIMIENTO()
On Error GoTo errx
Dim sSQL As String
Dim mRs As ADODB.Recordset
Dim sNum_Comprobante As String

If sACCION = "I" Then
    sSQL = "exec CN_MOVIMIENTO_MAN '$',$,'$','$','$',$ , '$','$','$','$','$',$,$,'$','$','$',$,'$',$,$,'$'"
    sSQL = VBsprintf(sSQL, sACCION, dNum_Transaccion, _
        TxtCod_SubDiario.Text, TxtAno.Text, TxtPeriodo.Text, _
        dNum_Registro, _
        sNum_Comprobante, DTPFecha.Value, _
        txtGlosa.Text, vusu, ComputerName(), Val(txtTipo_Cambio.Text), Val(txtTipo_Cambio_Otros.Text), _
        sCalendarioAjuste, txtCod_Moneda.Text, "S", 1, "S", 0, 0, "")
    Set mRs = GetRecordset(cCONNECT, sSQL)
    If Not mRs Is Nothing Then
        If sACCION = "I" Then
            dNum_Transaccion = mRs!Num_Transaccion
            dNum_Registro = mRs!Num_Registro
        End If
        mRs.Close
        Set mRs = Nothing
    End If
End If
Exit Sub
errx:
    errores err.Number
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            If Len(TxtCod_SubDiario) = 0 Then
                MsgBox "Ingrese Sub Diario", vbCritical
                TxtCod_SubDiario.SetFocus
                Exit Sub
            End If
            If Len(TxtAno) = 0 Then
                MsgBox "Ingrese Año", vbCritical
                TxtAno.SetFocus
                Exit Sub
            End If
            If Len(TxtPeriodo) = 0 Then
                MsgBox "Ingrese Periodo", vbCritical
                TxtPeriodo.SetFocus
                Exit Sub
            End If
            If Len(txtCod_Moneda) = 0 Then
                MsgBox "Ingrese Tipo de Moneda", vbCritical
                txtCod_Moneda.SetFocus
                Exit Sub
            End If
            If Len(txtNum_Ruc) = 0 Then
                MsgBox "Ingrese RUC", vbCritical
                txtNum_Ruc.SetFocus
                Exit Sub
            End If
            If Len(txtDoc_Sunat) = 0 Then
                MsgBox "Ingrese Documento Sunat", vbCritical
                txtDoc_Sunat.SetFocus
                Exit Sub
            End If
                        
            Call GRABAR_MOVIMIENTO

            If dNum_Registro = 0 Then Exit Sub
            
            FrmCancelaciónMasivaDet.dNum_Transaccion = dNum_Transaccion
            FrmCancelaciónMasivaDet.dNum_Registro = dNum_Registro
            FrmCancelaciónMasivaDet.sTipoDoc = txtDoc_Sunat
            FrmCancelaciónMasivaDet.sCod_TipoDiario = TxtCod_SubDiario
            FrmCancelaciónMasivaDet.sAno = TxtAno
            FrmCancelaciónMasivaDet.sPeriodo = TxtPeriodo
            FrmCancelaciónMasivaDet.sFec_Comprob = DTPFecha.Value
            FrmCancelaciónMasivaDet.dTipo_Cambio = Val(txtTipo_Cambio.Text)
            FrmCancelaciónMasivaDet.dTipo_Cambio_Otros = Val(txtTipo_Cambio_Otros.Text)
            FrmCancelaciónMasivaDet.sCod_Moneda = txtCod_Moneda.Text
            FrmCancelaciónMasivaDet.sGlosa = RTrim(txtGlosa.Text)
            FrmCancelaciónMasivaDet.sNum_Ruc = RTrim(txtNum_Ruc.Text)
            FrmCancelaciónMasivaDet.sCodTipAnex = RTrim(txtCod_TipAnex.Text)
            FrmCancelaciónMasivaDet.sCodAnxo = RTrim(txtCod_Anxo.Text)
            
            FrmCancelaciónMasivaDet.Show 1
            
        Case "SALIR"
            Unload Me
    End Select
End Sub

Public Function BUSCAR() As Boolean
On Error GoTo errores
Dim sSQL As String
Dim vBookmark As Variant

sSQL = "CN_SEL_MOVIMIENTO_DETALLE $"
sSQL = VBsprintf(sSQL, dNum_Transaccion)

vBookmark = GridEX1.Row
GridEX1.ClearFields

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

GridEX1.Row = vBookmark

GridEX1.Columns("Cod_ctaCont").Width = 1200
GridEX1.Columns("Des_CtaCont").Width = 2235
GridEX1.Columns("Flg_DebeHaber").Width = 390
GridEX1.Columns("Cod_TipDoc").Width = 405
GridEX1.Columns("Des_TipDoc").Width = 1335
GridEX1.Columns("Ser_Docum").Width = 645
GridEX1.Columns("Num_Docum").Width = 1500
GridEX1.Columns("Cod_Anxo").Width = 855
GridEX1.Columns("Analisis").Width = 2250
GridEX1.Columns("Tot_Debe_Soles").Visible = False
GridEX1.Columns("Tot_Haber_Soles").Visible = False
GridEX1.Columns("Tot_Debe_Dolares").Visible = False
GridEX1.Columns("Tot_Haber_Dolares").Visible = False

GridEX1.Columns("Imp_Debe_Soles").Width = 1200
GridEX1.Columns("Imp_Haber_Soles").Width = 1200
GridEX1.Columns("Imp_Debe_Dolares").Width = 1200
GridEX1.Columns("Imp_Haber_Dolares").Width = 1200


GridEX1.Columns("Glosa").Width = 3210
GridEX1.Columns("Fec_VenDoc").Width = 1500
GridEX1.Columns("Cod_CenCosto").Width = 1500
GridEX1.Columns("Des_Cencosto").Width = 1500
GridEX1.Columns("Cod_TipAnex").Width = 1500
GridEX1.Columns("Des_TipAnex").Width = 1500
GridEX1.Columns("Num_Corre").Width = 1500
GridEX1.Columns("DOC_SUNAT").Width = 1500
GridEX1.Columns("COD_MONEDA").Width = 1500
GridEX1.Columns("NOM_MONEDA").Width = 1500
GridEX1.Columns("TIPO_CAMBIO").Width = 1500
GridEX1.Columns("Imp_Certificado").Width = 1785
GridEX1.Columns("NUM_CORRE_CERTIFICADO").Width = 1770
GridEX1.Columns("Secuencia").Caption = "Secuencia"
GridEX1.Columns("Cod_ctaCont").Caption = "Cod_ctaCont"
GridEX1.Columns("Des_CtaCont").Caption = "Des_CtaCont"
GridEX1.Columns("Flg_DebeHaber").Caption = "Flg_DebeHaber"
GridEX1.Columns("Cod_TipDoc").Caption = "Cod_TipDoc"
GridEX1.Columns("Des_TipDoc").Caption = "Des_TipDoc"
GridEX1.Columns("Ser_Docum").Caption = "Ser_Docum"
GridEX1.Columns("Num_Docum").Caption = "Num_Docum"
GridEX1.Columns("Cod_Anxo").Caption = "Cod_Anxo"
GridEX1.Columns("Analisis").Caption = "Analisis"
GridEX1.Columns("Tot_Debe_Soles").Caption = "Tot_Debe_Soles"
GridEX1.Columns("Tot_Haber_Soles").Caption = "Tot_Haber_Soles"
GridEX1.Columns("Tot_Debe_Dolares").Caption = "Tot_Debe_Dolares"
GridEX1.Columns("Tot_Haber_Dolares").Caption = "Tot_Haber_Dolares"

GridEX1.Columns("Imp_Debe_Soles").Caption = "Imp.Debe Soles"
GridEX1.Columns("Imp_Haber_Soles").Caption = "Imp.Haber Soles"
GridEX1.Columns("Imp_Debe_Dolares").Caption = "Imp.Debe Dolares"
GridEX1.Columns("Imp_Haber_Dolares").Caption = "Imp.Haber Dolares"

GridEX1.Columns("Glosa").Caption = "Glosa"
GridEX1.Columns("Fec_VenDoc").Caption = "Fec_VenDoc"
GridEX1.Columns("Cod_CenCosto").Caption = "CenCosto"
GridEX1.Columns("Des_Cencosto").Caption = "Descrip.Cencosto"
GridEX1.Columns("Cod_TipAnex").Caption = "Cod_TipAnex"
GridEX1.Columns("Des_TipAnex").Caption = "Des_TipAnex"
GridEX1.Columns("Num_Corre").Caption = "Num_Corre"
GridEX1.Columns("DOC_SUNAT").Caption = "DOC_SUNAT"
GridEX1.Columns("COD_MONEDA").Caption = "COD_MONEDA"
GridEX1.Columns("NOM_MONEDA").Caption = "NOM_MONEDA"
GridEX1.Columns("TIPO_CAMBIO").Caption = "TIPO_CAMBIO"
GridEX1.Columns("Imp_Certificado").Caption = "Imp_Certificado"
GridEX1.Columns("NUM_CORRE_CERTIFICADO").Caption = "NUM_CORRE_CERTIFICADO"

GridEX1.Columns("secuencia").Width = 500
GridEX1.Columns("secuencia").Caption = "Sec"

GridEX1.ContinuousScroll = True

GridEX1.FrozenColumns = 2
Exit Function

errores:
    errores err.Number
End Function

Private Sub txtDes_TipDoc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtGlosa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtPeriodo_GotFocus()
    SelectionText TxtPeriodo
End Sub

Private Sub TxtCod_SubDiario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Busca_SubDiario("1")
    End If
End Sub

Private Sub TxtDes_SubDiario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Busca_SubDiario("2")
    End If
End Sub

Sub Busca_SubDiario(Tipo As String)
Dim oTipo As New frmBusqGeneral3
Dim iCol As Long

Set oTipo.oParent = Me

If Tipo = "1" Then
    strSQL = "SELECT cod_tipodiario as Codigo, Des_TipoDiario as Descripcion, flg_canjefacturasporpagarconletras as Flg from cn_tipodiario where cod_tipodiario like '" & Trim(TxtCod_SubDiario.Text) & "%'"
Else
    strSQL = "SELECT cod_tipodiario as Codigo, Des_TipoDiario as Descripcion, flg_canjefacturasporpagarconletras as Flg from cn_tipodiario where des_tipodiario like '%" & Trim(TxtDes_SubDiario.Text) & "%'"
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

    If rstAux.RecordCount = 1 Then
        Codigo = Trim(rstAux!Codigo)
        Descripcion = Trim(rstAux!Descripcion)
    End If
    
    If rstAux.RecordCount > 1 Then .Show vbModal
    
    If Codigo <> "" And rstAux.RecordCount > 0 Then
        TxtCod_SubDiario = Codigo
        TxtDes_SubDiario = Descripcion
        TxtAno.SetFocus
    End If
End With

Codigo = "": Descripcion = ""
Unload oTipo
Set oTipo = Nothing
rstAux.Close
Set rstAux = Nothing
End Sub

Private Sub TxtCod_Moneda_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCod_Moneda.Text) = "" Then
             Call MUESTRA_MONEDAS(3)
        Else
            Call MUESTRA_MONEDAS(1)
        End If
    End If
End Sub

Sub MUESTRA_MONEDAS(Tipo As Integer)
    Select Case Tipo
        Case 1:
            strSQL = "SELECT NOM_MONEDA from TG_MONEDA where Flg_Registro_Contable = 'S' AND COD_MONEDA = '" & txtCod_Moneda.Text & "'"
            txtNom_Moneda.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
            txtGlosa.SetFocus
        Case 2, 3:
            Dim oTipo As New frmBusqGeneral
            Dim rs As New ADODB.Recordset
            Set oTipo.oParent = Me
            
            If Tipo = 2 Then
                oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA  WHERE Flg_Registro_Contable = 'S' AND  NOM_MONEDA LIKE '" & Trim(txtNom_Moneda.Text) & "%'"
            Else
                oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA WHERE Flg_Registro_Contable = 'S' "
            End If
            
            oTipo.CARGAR_DATOS
            oTipo.Show 1
            If Codigo <> "" Then
                txtCod_Moneda.Text = Trim(Codigo)
                txtNom_Moneda.Text = Trim(Descripcion)
                txtGlosa.SetFocus
            End If
            Codigo = "": Descripcion = ""
            Set oTipo = Nothing
            Set rs = Nothing
    End Select
End Sub

Private Sub txtNum_Ruc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If txtNum_Ruc.Text = "" Then
            txtCod_TipAnex.Text = ""
            txtCod_Anxo.Text = ""
            SendKeys "{TAB}"
        Else
            Busca_Ruc 1
            KeyAscii = 0
        End If
    End If
End Sub

Sub Busca_Ruc(ByVal sOpccion As Integer)
    Dim rs As New ADODB.Recordset
    With frmBusqGeneral3
        Set .oParent = Me
        If sOpccion = 1 Then
            .sQuery = "select num_ruc as Ruc, Cod_TipAnex as Tipo, Cod_Anxo, Des_anexo as Descripcion From cn_anexoscontables where num_ruc like '" & txtNum_Ruc.Text & "%' order by num_ruc" 'and cod_tipanex ='" & "P" & "' order by num_ruc
        Else
            .sQuery = "select num_ruc as Ruc, Cod_TipAnex as Tipo, Cod_Anxo, Des_anexo as Descripcion From cn_anexoscontables where DES_ANEXO LIKE '%" & txtDes_Anexo & "%'  order by DES_ANEXO"
        End If
        
        .Caption = "Buscar Ruc"
        .CARGAR_DATOS
        .gexLista.Columns("Ruc").Width = 1500
        .gexLista.Columns("Cod_anxo").Width = 900
        .gexLista.Columns("Descripcion").Width = 3000
        
        If .gexLista.RowCount > 1 Then
            .Show vbModal
            If Trim(Codigo) <> "" Then
                txtNum_Ruc.Text = Codigo
                txtCod_TipAnex = Descripcion
                txtCod_Anxo.Text = TipoAdd
                txtDes_Anexo.Text = DevuelveCampo("select des_anexo from cn_anexoscontables where cod_tipanex ='" & Descripcion & "' and cod_anxo='" & TipoAdd & "'", cCONNECT)
                If sOpccion = 1 Then
                    SendKeys "{TAB}"
                    SendKeys "{TAB}"
                Else
                    SendKeys "{TAB}"
                End If
                Codigo = "": Descripcion = "": TipoAdd = ""
            Else
                txtNum_Ruc.SetFocus
            End If
        Else
            txtNum_Ruc.Text = .gexLista.Value(.gexLista.Columns("Ruc").Index)
            txtCod_TipAnex.Text = .gexLista.Value(.gexLista.Columns("Tipo").Index)
            txtCod_Anxo.Text = .gexLista.Value(.gexLista.Columns("cod_Anxo").Index)
            txtDes_Anexo.Text = .gexLista.Value(.gexLista.Columns("Descripcion").Index)
            If sOpccion = 1 Then
                SendKeys "{TAB}"
                SendKeys "{TAB}"
            Else
                SendKeys "{TAB}"
            End If
            
        End If
    End With
    
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Set rs = Nothing
End Sub

Private Sub txtDes_Anexo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Busca_Ruc 2
    End If
End Sub

Private Sub TxtDoc_Sunat_GotFocus()
    SelectionText txtDoc_Sunat
End Sub

Private Sub TxtDoc_Sunat_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Busca_TipoDocuSunat
        SendKeys "{TAB}"
    End If
End Sub

Sub Busca_TipoDocuSunat()
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me
oTipo.sQuery = "select Doc_Sunat as Codigo, cod_TipDoc as Tip_Doc, Des_TipDoc as Descripcion from cn_tiposdocum where Doc_Sunat<>'00' and Doc_Sunat LIKE '%" & Trim(txtDoc_Sunat.Text) & "%' order by Doc_Sunat"

oTipo.Caption = "Buscar Documento"
oTipo.CARGAR_DATOS

oTipo.gexLista.Columns("Codigo").Width = 900
oTipo.gexLista.Columns("Tip_Doc").Width = 900
oTipo.gexLista.Columns("Descripcion").Width = 3800

If oTipo.gexLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("tip_doc").Index)
    TipoAdd = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
End If

If Trim(Codigo) <> "" Then
    txtDoc_Sunat = Codigo
    sCod_tipdoc = Descripcion
    txtDes_TipDoc.Text = TipoAdd
    Codigo = "": Descripcion = "": TipoAdd = ""
Else
    txtDoc_Sunat.SetFocus
End If
Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub

Private Sub TxtPeriodo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        SendKeys "{TAB}"
    End If
End Sub

Public Sub LimpiaDatos()
    TxtCod_SubDiario = ""
    TxtDes_SubDiario = ""
    TxtAno = ""
    TxtPeriodo = ""
    txtCod_Moneda = ""
    txtNom_Moneda = ""
    txtTipo_Cambio = ""
    txtTipo_Cambio_Otros = ""
    txtGlosa = ""
    txtNum_Ruc = ""
    txtDes_Anexo = ""
    txtCod_TipAnex = ""
    txtCod_Anxo = ""
    txtDoc_Sunat = ""
    txtDes_TipDoc = ""
End Sub
