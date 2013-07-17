VERSION 5.00
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "NumBox.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmAsocDocumAdministr 
   Caption         =   "Asociar con Documento Administrativo"
   ClientHeight    =   3045
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7215
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3045
   ScaleWidth      =   7215
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraData2 
      Height          =   2100
      Left            =   30
      TabIndex        =   0
      Top             =   15
      Width           =   7095
      Begin VB.CheckBox chkCanceladas 
         Caption         =   "Cance lados"
         Height          =   405
         Left            =   6195
         TabIndex        =   24
         Top             =   810
         Width           =   795
      End
      Begin VB.OptionButton optDocumentoContable 
         Caption         =   "Documento &Contable"
         Height          =   405
         Left            =   2490
         TabIndex        =   13
         Top             =   225
         Width           =   1815
      End
      Begin VB.OptionButton optCtaCteSistemaAdministrativo 
         Caption         =   "Obtener Documento del Sist. Administrativo "
         Height          =   405
         Left            =   105
         TabIndex        =   12
         Top             =   240
         Value           =   -1  'True
         Width           =   2355
      End
      Begin VB.CommandButton cmdNuevoDocum 
         Caption         =   "Nuevo Documento"
         Height          =   315
         Left            =   4275
         TabIndex        =   11
         Top             =   765
         Width           =   1830
      End
      Begin VB.TextBox txtSer_Docum 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1125
         TabIndex        =   10
         Top             =   1230
         Width           =   495
      End
      Begin VB.TextBox txtNum_Docum 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2430
         TabIndex        =   9
         Top             =   1230
         Width           =   1755
      End
      Begin VB.TextBox txtDes_TipDoc 
         Height          =   285
         Left            =   1770
         TabIndex        =   8
         Top             =   780
         Width           =   2415
      End
      Begin VB.TextBox txtDoc_Sunat 
         Height          =   285
         Left            =   1125
         TabIndex        =   7
         Top             =   780
         Width           =   495
      End
      Begin VB.TextBox txtDes_TipoOri 
         Enabled         =   0   'False
         Height          =   300
         Left            =   5385
         TabIndex        =   6
         Top             =   270
         Width           =   1530
      End
      Begin VB.TextBox txtCod_TipoOri 
         Enabled         =   0   'False
         Height          =   300
         Left            =   4950
         TabIndex        =   5
         Top             =   270
         Width           =   375
      End
      Begin VB.TextBox txtNum_Corre 
         Enabled         =   0   'False
         Height          =   300
         Left            =   1125
         TabIndex        =   4
         Top             =   1710
         Width           =   1800
      End
      Begin VB.TextBox txtSec_Corre 
         Enabled         =   0   'False
         Height          =   300
         Left            =   3735
         TabIndex        =   3
         Top             =   1710
         Width           =   435
      End
      Begin VB.TextBox txtCod_Moneda_Asociada 
         Enabled         =   0   'False
         Height          =   285
         Left            =   4920
         TabIndex        =   2
         Top             =   1725
         Width           =   450
      End
      Begin VB.TextBox txtNom_Moneda_Asociada 
         Enabled         =   0   'False
         Height          =   285
         Left            =   5430
         TabIndex        =   1
         Top             =   1725
         Width           =   1455
      End
      Begin NumBoxProject.NumBox txtFec_VenDoc 
         Height          =   300
         Left            =   4950
         TabIndex        =   14
         Top             =   1245
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         TypeVal         =   3
         Mask            =   "99/99/9999"
         Formato         =   "dd/MM/yyyy"
         AllowedMask     =   -1
         MaskLen         =   10
         Aling           =   2
         Text            =   ""
         CanEmpty        =   -1
         ShowError       =   0
         Locked          =   0   'False
         Enabled         =   0   'False
         BackColor       =   -2147483633
         ForeColor       =   -2147483630
         DecimalNumber   =   0
      End
      Begin VB.Label Label10 
         Caption         =   "Número Docum"
         Height          =   375
         Left            =   1770
         TabIndex        =   22
         Top             =   1200
         Width           =   615
      End
      Begin VB.Label Label9 
         Caption         =   "Serie Docum"
         Height          =   375
         Left            =   120
         TabIndex        =   21
         Top             =   1185
         Width           =   630
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Documento"
         Height          =   195
         Left            =   120
         TabIndex        =   20
         Top             =   840
         Width           =   825
      End
      Begin VB.Label Label13 
         Caption         =   "Fecha Vencim"
         Height          =   375
         Left            =   4305
         TabIndex        =   19
         Top             =   1200
         Width           =   600
      End
      Begin VB.Label Label21 
         Caption         =   "Tipo Origen"
         Height          =   450
         Left            =   4425
         TabIndex        =   18
         Top             =   180
         Width           =   795
      End
      Begin VB.Label Label22 
         Caption         =   "Num. Correlativo"
         Height          =   375
         Left            =   120
         TabIndex        =   17
         Top             =   1635
         Width           =   900
      End
      Begin VB.Label Label23 
         Caption         =   "Sec. Correlativo"
         Height          =   390
         Left            =   2955
         TabIndex        =   16
         Top             =   1635
         Width           =   780
      End
      Begin VB.Label Label25 
         Caption         =   "Moneda Docum"
         Height          =   390
         Left            =   4290
         TabIndex        =   15
         Top             =   1665
         Width           =   615
      End
   End
   Begin FunctionsButtons.FunctButt acbOkCancel 
      Height          =   525
      Left            =   2415
      TabIndex        =   23
      Top             =   2400
      Width           =   2325
      _ExtentX        =   4101
      _ExtentY        =   926
      Custom          =   $"frmAsocDocumAdministr.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1100
      ControlHeigth   =   500
      ControlSeparator=   80
   End
End
Attribute VB_Name = "frmAsocDocumAdministr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public sCod_tipdoc As String
Public sFlg_Anticipos As String
Public oParent As Object
Public sAccion As String
Public dNum_Transaccion As Long
Public sAno As String
Public sPeriodo As String
Public sCod_TipoDiario As String
Public dNum_Registro As Long
Public sFec_Comprob As String
Public sSecuencia As String

Public sNum_Ruc As String
Public dImportePendienteDocum As Double
Public dImporteTotalDocum As Double
Public sCod_TipAnex As String
Public sCod_Anxo As String
Public sFlg_TipMondoc As String
Public sCancelaCtaCte As String

Private Sub acbOkCancel_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Grabar
        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Private Sub TxtDoc_Sunat_GotFocus()
SelectionText txtDoc_Sunat
End Sub

Private Sub TxtDoc_Sunat_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    Call Busca_TipoDocuSunat
End If
End Sub


Sub Busca_TipoDocuSunat()
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

Set oTipo.oParent = Me
oTipo.sQuery = "select Doc_Sunat as Codigo, cod_TipDoc as Tip_Doc, Des_TipDoc as Descripcion from cn_tiposdocum where Doc_Sunat<>'00' and Doc_Sunat LIKE '%" & Trim(txtDoc_Sunat.Text) & "%' order by Doc_Sunat"

oTipo.Caption = "Buscar Documento"
oTipo.Cargar_Datos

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
    txtDoc_Sunat = Codigo 'oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
    sCod_tipdoc = Descripcion  'oTipo.gexLista.Value(oTipo.gexLista.Columns("tip_doc").Index)
    sFlg_Anticipos = DevuelveCampo("SELECT FLG_ANTICIPOS FROM CN_TIPOSDOCUM WHERE COD_TIPDOC = '" & sCod_tipdoc & "'", cCONNECT)
    If optCtaCteSistemaAdministrativo.Value Then
        txtCod_TipoOri = "CO"
        txtDes_TipoOri = DevuelveCampo("SELECT DES_TIPOORI FROM Cn_Tipo_Origen WHERE COD_TIPOORI = '" & txtCod_TipoOri.Text & "'", cCONNECT)
    Else
        txtCod_TipoOri = ""
        txtDes_TipoOri = ""
    End If
    txtDes_TipDoc.Text = TipoAdd
    Codigo = "": Descripcion = "": TipoAdd = ""
    
    
    
    If optCtaCteSistemaAdministrativo.Value = True Then
        txtSer_Docum.Enabled = False
        txtNum_Docum.Enabled = False
        ObtieneDocumCtaCte
        
    Else
        txtSer_Docum.Enabled = True
        txtNum_Docum.Enabled = True
        txtSer_Docum.SetFocus
    End If
Else
    txtDoc_Sunat.SetFocus
End If
Unload oTipo
Set oTipo = Nothing
Set Rs = Nothing
End Sub



Private Sub txtSer_Docum_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
        If IsNumeric(txtSer_Docum.Text) And RTrim(txtSer_Docum.Text) <> "" Then
            txtSer_Docum = StrZero(txtSer_Docum.Text, 3)
        End If
        
        txtNum_Docum.SetFocus
    End If
End Sub

Private Sub txtNum_Docum_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
        acbOkCancel.SetFocus
    End If
End Sub

Private Sub cmdNuevoDocum_Click()
    Load FrmAddDocum
    FrmAddDocum.sAccion = "I"
    FrmAddDocum.bEsOtroDocumento = True
    FrmAddDocum.txtCod_TipAne.Text = "P"
    FrmAddDocum.inpFec_EmiDoc.Text = sFec_Comprob
    FrmAddDocum.InpFec_RegDoc.Text = sFec_Comprob
    FrmAddDocum.txtNum_Ruc.Text = sNum_Ruc
    FrmAddDocum.Show vbModal
    If FrmAddDocum.vOk Then
        sCod_tipdoc = FrmAddDocum.sCod_tipdoc
        txtDoc_Sunat = DevuelveCampo("SELECT DOC_SUNAT FROM CN_TIPOSDOCUM WHERE COD_TIPDOC = '" & sCod_tipdoc & "'", cCONNECT)
        txtNum_Corre.Text = FrmAddDocum.sNum_Corre
        dImporteTotalDocum = FrmAddDocum.dImp_Total
        dImportePendienteDocum = FrmAddDocum.dImp_Pendiente
        txtSer_Docum = FrmAddDocum.sSer_Docum
        txtNum_Docum = FrmAddDocum.sNum_Docum
        txtDes_TipDoc = FrmAddDocum.sDes_TipDoc
        txtCod_TipoOri = "CO"
        txtDes_TipoOri = DevuelveCampo("SELECT DES_TIPOORI FROM Cn_Tipo_Origen WHERE COD_TIPOORI = '" & txtCod_TipoOri.Text & "'", cCONNECT)
        sFlg_Anticipos = DevuelveCampo("SELECT FLG_ANTICIPOS FROM CN_TIPOSDOCUM WHERE COD_TIPDOC = '" & sCod_tipdoc & "'", cCONNECT)
    End If
    Set FrmAddDocum = Nothing
    
    
End Sub


Private Function ObtieneDocumCtaCte() As Boolean
        Load frmShowCN_DocumCtaCte
        Set frmShowCN_DocumCtaCte.oParent = Me
        frmShowCN_DocumCtaCte.sCod_TipAnex = sCod_TipAnex
        frmShowCN_DocumCtaCte.sCod_Anxo = sCod_Anxo
        frmShowCN_DocumCtaCte.sNum_Ruc = sNum_Ruc
        frmShowCN_DocumCtaCte.sDoc_Sunat = txtDoc_Sunat.Text
        frmShowCN_DocumCtaCte.sFlg_Status_Pago = IIf(chkCanceladas.Value = "1", "C", "P")
        frmShowCN_DocumCtaCte.sNum_Docum_search = txtNum_Docum.Text
        frmShowCN_DocumCtaCte.Buscar
        frmShowCN_DocumCtaCte.Show vbModal
        If frmShowCN_DocumCtaCte.bOk Then
            txtNum_Corre.Text = frmShowCN_DocumCtaCte.sNum_Corre
            dImporteTotalDocum = frmShowCN_DocumCtaCte.dImp_Total
            dImportePendienteDocum = frmShowCN_DocumCtaCte.dImp_Pendiente
            sFlg_TipMondoc = frmShowCN_DocumCtaCte.sFlg_TipMondoc
            
            txtCod_Moneda_Asociada.Text = frmShowCN_DocumCtaCte.sCod_Moneda
            txtNom_Moneda_Asociada.Text = frmShowCN_DocumCtaCte.sNom_Moneda
            
'            If RTrim(sFlg_TipMondoc) = "" Then
'                txtCod_Moneda.Text = "USD"
'                txtNom_Moneda.Text = DevuelveCampo("SELECT NOM_MONEDA FROM TG_MONEDA WHERE COD_MONEDA = '" & txtCod_Moneda & "'", cCONNECT)
'            Else
'                txtCod_Moneda.Text = frmShowCN_DocumCtaCte.sCod_Moneda
'                txtNom_Moneda.Text = frmShowCN_DocumCtaCte.sNom_Moneda
'            End If
            
            txtSer_Docum = frmShowCN_DocumCtaCte.sSer_Docum
            txtNum_Docum = frmShowCN_DocumCtaCte.sNum_Docum
            txtDes_TipDoc = frmShowCN_DocumCtaCte.sDes_TipDoc

        End If
        Set frmShowCN_DocumCtaCte = Nothing
End Function



Private Sub Grabar()
On Error GoTo errx
Dim sSQL As String
Dim sFlg_DebeHaber As String
Dim dImporte_Soles As Double
Dim dImporte_dolares As Double
Dim dImporte_Otros As Double


sSQL = "CN_Asociar_Doc_Administrativo $, $ , '$','$','$'"

sSQL = VBsprintf(sSQL, dNum_Transaccion, sSecuencia, txtCod_TipoOri, txtNum_Corre, sCancelaCtaCte)

ExecuteCommandSQL cCONNECT, sSQL

oParent.Buscar
oParent.oParent.Buscar
Unload Me

Exit Sub
errx:
    errores err.Number
End Sub


