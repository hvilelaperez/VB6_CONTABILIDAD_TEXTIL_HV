VERSION 5.00
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "numbox.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmAddDocum 
   Caption         =   "Documentos"
   ClientHeight    =   4980
   ClientLeft      =   1170
   ClientTop       =   3225
   ClientWidth     =   12045
   LinkTopic       =   "Form1"
   ScaleHeight     =   4980
   ScaleWidth      =   12045
   Begin VB.Frame FraDatos 
      Height          =   4230
      Left            =   0
      TabIndex        =   29
      Top             =   0
      Width           =   11895
      Begin VB.TextBox TxtCod_AreaResponsable 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1560
         MaxLength       =   10
         TabIndex        =   21
         Top             =   2040
         Width           =   600
      End
      Begin VB.TextBox TxtDes_AreaResponsable 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2160
         TabIndex        =   22
         Top             =   2040
         Width           =   2760
      End
      Begin VB.TextBox txtDes_TipDoc 
         Height          =   285
         Left            =   4515
         TabIndex        =   2
         Top             =   210
         Width           =   2625
      End
      Begin VB.TextBox txtCod_TipDoc 
         Height          =   285
         Left            =   3795
         MaxLength       =   4
         TabIndex        =   1
         Top             =   210
         Width           =   600
      End
      Begin VB.TextBox TxtTipoDocSunat 
         Height          =   285
         Left            =   1560
         MaxLength       =   3
         TabIndex        =   0
         Top             =   195
         Width           =   480
      End
      Begin VB.Frame FraMontos 
         BorderStyle     =   0  'None
         Height          =   1215
         Left            =   135
         TabIndex        =   42
         Top             =   2850
         Width           =   11295
         Begin VB.TextBox InpOtr_ImpTot 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   8355
            TabIndex        =   52
            Text            =   "0"
            Top             =   915
            Width           =   1605
         End
         Begin VB.TextBox InpOtros_Otros 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   8370
            TabIndex        =   27
            Text            =   "0"
            Top             =   585
            Width           =   1605
         End
         Begin VB.TextBox InpDol_ImpTot 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   5430
            TabIndex        =   51
            Text            =   "0"
            Top             =   915
            Width           =   1605
         End
         Begin VB.TextBox InpDol_Otros 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   5430
            TabIndex        =   26
            Text            =   "0"
            Top             =   555
            Width           =   1605
         End
         Begin VB.TextBox InpSol_ImpTot 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   2505
            TabIndex        =   50
            Text            =   "0"
            Top             =   930
            Width           =   1605
         End
         Begin VB.TextBox InpSol_Otros 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   2505
            TabIndex        =   25
            Text            =   "0"
            Top             =   555
            Width           =   1605
         End
         Begin VB.Label LblOtros 
            Caption         =   "Otros :"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   15
            TabIndex        =   47
            Top             =   675
            Width           =   855
         End
         Begin VB.Label Label23 
            Alignment       =   2  'Center
            BackColor       =   &H00C0C0C0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "SOLES"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H0000FFFF&
            Height          =   255
            Left            =   2280
            TabIndex        =   46
            Top             =   180
            Width           =   2055
         End
         Begin VB.Label Label24 
            Alignment       =   2  'Center
            BackColor       =   &H00C0C0C0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "DOLARES"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H0000FFFF&
            Height          =   255
            Left            =   5160
            TabIndex        =   45
            Top             =   195
            Width           =   2055
         End
         Begin VB.Label Label25 
            Alignment       =   2  'Center
            BackColor       =   &H00C0C0C0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "OTROS"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H0000FFFF&
            Height          =   255
            Left            =   8040
            TabIndex        =   44
            Top             =   195
            Width           =   2055
         End
         Begin VB.Label Label22 
            Caption         =   "Importe Total :"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   0
            TabIndex        =   43
            Top             =   1035
            Width           =   1215
         End
      End
      Begin VB.TextBox TxtCod_Anexo 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   7480
         TabIndex        =   9
         Top             =   630
         Width           =   600
      End
      Begin VB.TextBox txtGlosa 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1560
         MaxLength       =   100
         TabIndex        =   23
         Top             =   2445
         Width           =   6615
      End
      Begin VB.TextBox txtDes_Moneda 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   2280
         TabIndex        =   19
         Top             =   1725
         Width           =   3945
      End
      Begin VB.TextBox txtCod_Moneda 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1560
         MaxLength       =   4
         TabIndex        =   18
         Top             =   1710
         Width           =   600
      End
      Begin VB.TextBox txtDes_TipIte 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2280
         TabIndex        =   15
         Top             =   1350
         Width           =   3945
      End
      Begin VB.TextBox txtCod_TipIte 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1560
         MaxLength       =   4
         TabIndex        =   14
         Top             =   1350
         Width           =   600
      End
      Begin VB.TextBox TxtCod_TipCan 
         Height          =   285
         Left            =   7845
         TabIndex        =   16
         Top             =   1350
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.TextBox TxtDes_TipCan 
         Height          =   285
         Left            =   8520
         TabIndex        =   17
         Top             =   1350
         Visible         =   0   'False
         Width           =   3135
      End
      Begin VB.TextBox txtNum_Ruc 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   5520
         MaxLength       =   11
         TabIndex        =   7
         Top             =   630
         Width           =   1545
      End
      Begin VB.TextBox txtDes_Anexo 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   8160
         TabIndex        =   10
         Top             =   630
         Width           =   3720
      End
      Begin VB.CommandButton CmdProveedor 
         Caption         =   "..."
         Height          =   270
         Left            =   7080
         TabIndex        =   8
         Top             =   630
         Width           =   350
      End
      Begin VB.TextBox txtCod_TipAne 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1560
         MaxLength       =   4
         TabIndex        =   5
         Top             =   630
         Width           =   360
      End
      Begin VB.TextBox txtDes_TipAne 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1920
         MaxLength       =   30
         TabIndex        =   6
         Top             =   630
         Width           =   2985
      End
      Begin VB.TextBox txtNum_Docum 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   9270
         MaxLength       =   14
         TabIndex        =   4
         Top             =   240
         Width           =   1200
      End
      Begin VB.TextBox txtSer_Docum 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   7830
         MaxLength       =   3
         TabIndex        =   3
         Top             =   240
         Width           =   600
      End
      Begin NumBoxProject.NumBox inpFec_EmiDoc 
         Height          =   285
         Left            =   1560
         TabIndex        =   11
         Top             =   990
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   503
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
         Enabled         =   -1  'True
         BackColor       =   -2147483633
         ForeColor       =   -2147483630
         DecimalNumber   =   0
      End
      Begin NumBoxProject.NumBox InpFec_RegDoc 
         Height          =   285
         Left            =   4200
         TabIndex        =   12
         Top             =   990
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   503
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
         Enabled         =   -1  'True
         BackColor       =   -2147483633
         ForeColor       =   -2147483630
         DecimalNumber   =   0
      End
      Begin NumBoxProject.NumBox InpFacEquMon 
         Height          =   285
         Left            =   9600
         TabIndex        =   24
         Tag             =   "SET/VALID"
         Top             =   1710
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   503
         TypeVal         =   2
         Mask            =   "9,999,999,999.999"
         Formato         =   "#,###,###,###.###"
         AllowedMask     =   -1
         MaskLen         =   10
         Aling           =   3
         Text            =   "0.000"
         CanEmpty        =   -1
         ShowError       =   0
         Locked          =   0   'False
         Enabled         =   -1  'True
         BackColor       =   -2147483633
         ForeColor       =   -2147483630
         DecimalNumber   =   3
      End
      Begin NumBoxProject.NumBox InpTipo_Cambio 
         Height          =   285
         Left            =   7200
         TabIndex        =   20
         Tag             =   "SET/VALID"
         Top             =   1710
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   503
         TypeVal         =   2
         Mask            =   "9,999,999,999.999"
         Formato         =   "#,###,###,###.###"
         AllowedMask     =   -1
         MaskLen         =   10
         Aling           =   3
         Text            =   "0.000"
         CanEmpty        =   -1
         ShowError       =   0
         Locked          =   0   'False
         Enabled         =   -1  'True
         BackColor       =   -2147483633
         ForeColor       =   -2147483630
         DecimalNumber   =   3
      End
      Begin NumBoxProject.NumBox InpFec_VenDoc 
         Height          =   285
         Left            =   7800
         TabIndex        =   13
         Top             =   990
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   503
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
         Enabled         =   -1  'True
         BackColor       =   -2147483633
         ForeColor       =   -2147483630
         DecimalNumber   =   0
      End
      Begin VB.Label Label1 
         Caption         =   "Fecha Vencimiento :"
         Height          =   255
         Left            =   6120
         TabIndex        =   54
         Top             =   1065
         Width           =   1575
      End
      Begin VB.Label Label53 
         AutoSize        =   -1  'True
         Caption         =   "Area Responsable:"
         Height          =   195
         Left            =   120
         TabIndex        =   53
         Top             =   2115
         Width           =   1350
      End
      Begin VB.Label Label3 
         Caption         =   "Tipo Documento :"
         Height          =   255
         Left            =   2475
         TabIndex        =   49
         Top             =   210
         Width           =   1335
      End
      Begin VB.Label Label43 
         Caption         =   "Tipo de Doc. Sunat:"
         Height          =   435
         Left            =   120
         TabIndex        =   48
         Top             =   180
         Width           =   1095
      End
      Begin VB.Label Label32 
         Caption         =   "Glosa :"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   120
         TabIndex        =   41
         Top             =   2475
         Width           =   1215
      End
      Begin VB.Label Label10 
         Caption         =   "Tipo de Item :"
         Height          =   255
         Left            =   120
         TabIndex        =   40
         Top             =   1410
         Width           =   1215
      End
      Begin VB.Label Label11 
         Caption         =   "Codigo Moneda :"
         Height          =   255
         Left            =   120
         TabIndex        =   39
         Top             =   1755
         Width           =   1335
      End
      Begin VB.Label LblEquivalencia 
         Caption         =   "Equivalencia :"
         Height          =   255
         Left            =   8400
         TabIndex        =   38
         Top             =   1755
         Width           =   1095
      End
      Begin VB.Label Label27 
         Caption         =   "T./C.:"
         Height          =   255
         Left            =   6720
         TabIndex        =   37
         Top             =   1755
         Width           =   495
      End
      Begin VB.Label Label7 
         Caption         =   "Fecha Emisión :"
         Height          =   255
         Left            =   120
         TabIndex        =   36
         Top             =   1065
         Width           =   1335
      End
      Begin VB.Label Label8 
         Caption         =   "Registro :"
         Height          =   255
         Left            =   3360
         TabIndex        =   35
         Top             =   1065
         Width           =   735
      End
      Begin VB.Label Label41 
         Caption         =   "Tipo Cancelación :"
         Height          =   255
         Left            =   6360
         TabIndex        =   34
         Top             =   1425
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.Label Label28 
         Caption         =   "R.U.C."
         Height          =   255
         Left            =   4920
         TabIndex        =   33
         Top             =   690
         Width           =   615
      End
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         Caption         =   "Tipo de Anexo :"
         Height          =   195
         Left            =   120
         TabIndex        =   32
         Top             =   690
         Width           =   1125
      End
      Begin VB.Label Label5 
         Caption         =   "Numero"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   8550
         TabIndex        =   31
         Top             =   285
         Width           =   735
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Serie"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   7350
         TabIndex        =   30
         Top             =   285
         Width           =   450
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4785
      TabIndex        =   28
      Top             =   4365
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmAddDocum.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "FrmAddDocum"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sNum_Ruc As String
Public sCod_TipAnex As String
Public sCod_Anxo As String
Public oParent As Object
Public sDoc_Sunat As String
Public sNum_Corre As String
Public dImp_Total As Double
Public dImp_Pendiente As Double
Public sCod_Moneda As String
Public sNom_Moneda As String
Public sFlg_TipMondoc As String
Public sSer_Docum As String
Public sNum_Docum As String
Public sDes_TipDoc As String
Public sAno_RegistroDocum As String
Public sPeriodo_RegistroDocum As String
Public sNum_RegistroDocum As String
Public sFec_Documento As String
Public sFec_Registro As String
Public sFec_VenDoc As String
Public bOk As Boolean
Public sCod_tipdoc As String
Public bEsOtroDocumento As Boolean
Public sAccion As String
Dim strSQL As String
Public Codigo As String, Descripcion As String, TipoAdd As String


Private sflag As String
Public lValidRegistro As Boolean
Public sTipoMoneda     As String
Public dTipoCambio     As Double
Private WithEvents mfrmDatos  As frmDatos
Attribute mfrmDatos.VB_VarHelpID = -1
Public dTipoCambioDoc As Double

Public vOk As Boolean


Public Flg_Det As String

Public sNum_Importacion As String


Private Sub CmdProveedor_Click()
'Load frmMantAnxCon
'frmMantAnxCon.MantFunc1_ActionClick 1, 0, "ADICIONAR"
'BuscaCombo Trim(txtCod_TipAne.Text), 2, frmMantAnxCon.cboTipAnex
'frmMantAnxCon.txt_desTip.Text = Trim(txtDes_Anexo.Text)
'frmMantAnxCon.Show vbModal
'txtNum_Ruc = frmMantAnxCon.sNum_Ruc
'Set frmMantAnxCon = Nothing
'If txtNum_Ruc.Enabled And Me.Visible Then
'    txtNum_Ruc.SetFocus
'End If
End Sub



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    Call Grabar
Case "CANCELAR"
    vOk = False
    Unload Me
End Select
End Sub

Sub Grabar()

Dim strNumCorre As String
Dim mRS As ADODB.Recordset

On Error GoTo errGrabar

If Not bEsOtroDocumento Then
    If Not oParent.bGeneracionImplicita Then
        oParent.bGeneracionImplicita = True
        oParent.SALVAR_DATOS
        sNum_Importacion = oParent.TxtNumImportacion
        oParent.Accion = "U"
    End If
End If

txtCod_TipAne.Text = FixNulos(txtCod_TipAne.Text, vbString)
txtNum_Ruc.Text = FixNulos(txtNum_Ruc.Text, vbString)
TxtCod_Anexo.Text = FixNulos(TxtCod_Anexo.Text, vbString)
inpFec_EmiDoc.Text = inpFec_EmiDoc.Text
InpFec_RegDoc.Text = InpFec_RegDoc.Text
InpFec_VenDoc.Text = InpFec_VenDoc.Text
TxtCod_TipCan.Text = FixNulos(TxtCod_TipCan.Text, vbString)
txtCod_TipIte.Text = FixNulos(txtCod_TipIte.Text, vbString)
txtCod_Moneda.Text = FixNulos(txtCod_Moneda.Text, vbString)
InpTipo_Cambio.Text = FixNulos(InpTipo_Cambio.Text, vbDouble)
InpFacEquMon.Text = FixNulos(InpFacEquMon.Text, vbDouble)

vOk = False

strSQL = "UP_MAN_CN_DOCUM_ADICIONAL '" & sAccion & "','" & sNum_Corre & "','" & txtCod_TipAne.Text & "','" & _
                    Trim(TxtCod_Anexo.Text) & "','" & Trim(txtCod_TipDoc.Text) & "','" & txtSer_Docum.Text & "','" & txtNum_Docum.Text & "','','" & _
                    inpFec_EmiDoc.Text & "','" & InpFec_RegDoc.Text & "','" & InpFec_VenDoc.Text & "','" & txtCod_TipIte.Text & "','" & _
                    txtCod_Moneda.Text & "','" & InpFacEquMon.Text & "','" & InpTipo_Cambio.Text & "','" & _
                    Trim(txtGlosa.Text) & "','FA','" & vusu & "'," & _
                    InpSol_Otros.Text & "," & InpDol_Otros.Text & "," & InpOtros_Otros.Text & "," & _
                    InpSol_ImpTot.Text & "," & InpDol_ImpTot.Text & "," & InpOtr_ImpTot.Text & "," & _
                    "'','',NULL,0,'" & sNum_Importacion & "','S','" & TxtCod_AreaResponsable & "'"

Set mRS = GetRecordset(cCONNECT, strSQL)

strNumCorre = mRS!Num_Corre

sNum_Corre = strNumCorre
sCod_Moneda = txtCod_Moneda.Text
sNom_Moneda = txtDes_Moneda.Text
sFlg_TipMondoc = sTipoMoneda
If sFlg_TipMondoc = "1" Then
    dImp_Total = InpSol_ImpTot.Text
    dImp_Pendiente = InpSol_ImpTot.Text
Else
    dImp_Total = InpDol_ImpTot.Text
    dImp_Pendiente = InpDol_ImpTot.Text
End If

sCod_tipdoc = txtCod_TipDoc.Text
sDes_TipDoc = txtDes_TipDoc.Text
sSer_Docum = txtSer_Docum.Text
sNum_Docum = txtNum_Docum.Text
'sAno_RegistroDocum = mRS!Ano_Registro
'sPeriodo_RegistroDocum = mRS!Mes_Registro
'sNum_RegistroDocum = mRS!Num_Registro
sFec_Documento = inpFec_EmiDoc.Text
sFec_Registro = InpFec_RegDoc.Text
sFec_VenDoc = InpFec_VenDoc.Text
bOk = True

vOk = True


Unload Me
Exit Sub
errGrabar:
    vOk = False
    ErrorHandler err, "Grabar"
End Sub

Private Sub InpDol_Otros_GotFocus()
    InpDol_Otros_LostFocus
    SelectionText ActiveControl
End Sub

Private Sub InpDol_Otros_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then FunctButt1.SetFocus
End Sub

Private Sub InpDol_Otros_LostFocus()
Dim Reg As ADODB.Recordset

    Set Reg = New ADODB.Recordset
    Reg.ActiveConnection = cCONNECT
    Reg.CursorLocation = adUseClient
    Reg.CursorType = adOpenStatic
    
    If Trim(InpDol_Otros.Text) = "" Then
        InpDol_Otros.Text = "0.00"
    End If
    
    
Select Case sTipoMoneda
    Case "2", " "
        InpDol_ImpTot.Text = Format(Val(InpDol_Otros.Text), "#######0.00")
        InpSol_Otros.Text = Format((Val(InpDol_Otros.Text) * dTipoCambio), "#######0.00")
        
        InpSol_ImpTot.Text = Format(Val(InpSol_Otros.Text), "#######0.00")
        
End Select
Set Reg = Nothing
End Sub

Private Sub InpFacEquMon_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtGlosa.SetFocus
    End If
End Sub

Private Sub inpFec_EmiDoc_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    SendKeys "{TAB}"
End If
End Sub

Private Sub InpFec_RegDoc_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    SendKeys "{TAB}"
End If
End Sub

Private Sub InpFec_RegDoc_LostFocus()
Dim omess As clsMessages
Dim aMess(4)


dTipoCambio = FixNulos(DevuelveCampo("SELECT isnull(tipo_Venta,0) FROM CN_TIPOCAMBIO WHERE FECHA = '" & inpFec_EmiDoc.Text & "'", cCONNECT), vbDouble)
dTipoCambioDoc = dTipoCambio
InpTipo_Cambio.Text = dTipoCambio
    
If dTipoCambio = 0 Then
    Aviso "Tipo de Cambio Inexistente", 2
    Me.inpFec_EmiDoc.SetFocus
    Exit Sub
End If

End Sub

Private Sub InpFec_Solicitud_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    If sTipoMoneda = "1" Then
        KeyAscii = 0
        SendKeys "{TAB}"
    Else
        KeyAscii = 0
        InpDol_Otros.SetFocus
    End If
'    FunctButt1.SetFocus
End If
End Sub



Private Sub InpFec_VenDoc_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    SendKeys "{TAB}"
End If
End Sub

Private Sub InpOtros_Otros_GotFocus()
    SelectionText ActiveControl
End Sub

Private Sub InpOtros_Otros_LostFocus()
Select Case sTipoMoneda
    Case " "
        InpOtr_ImpTot.Text = Format(Val(InpOtros_Otros.Text), "#######0.00")
        
        If Val(InpFacEquMon.Text) <> 0 Then
            InpDol_ImpTot.Text = Format(Val(InpDol_Otros.Text), "#######0.00")
        End If
        'InpOtros_Otros.Text = Format((Val(InpDol_Otros.Text) * dTipoCambio), "#######0.00")
        
'        Select Case txtCod_TipPro.Text
'            Case "S"            'Servicios Externos
'                If UCase(txtCod_TipDoc) <> "BV" Then
'                    InpSol_Igv.Text = Format((Val(InpSol_ImpGra.Text) * 0.18), "#######0.00")
'                End If
'                InpSol_ImpTot.Text = Format(Val(InpSol_ImpGra.Text) + Val(InpSol_Otros.Text) + Val(InpImp_BolVentaSol), "#######0.00")
'            Case "I"            'Importaciones
'                If Val(InpVal_CifDol.Text) <> 0 Then
'                    If UCase(txtCod_TipDoc) <> "BV" Then
'                        InpSol_Igv.Text = Format((Val(InpSol_ImpGra.Text) + Val(InpVal_CifSol.Text)) * 0.18, "#######0.00")
'                    End If
'                    InpSol_ImpTot.Text = Format(Val(InpSol_ImpGra.Text) + Val(InpSol_ImpNoGra.Text) + Val(InpSol_Igv.Text) + Val(InpSol_Redondeo.Text) + Val(InpSol_Otros.Text) + Val(InpSol_OtrosImp.Text) + Val(InpImp_BolVentaSol), "#######0.00")
'                Else
'                    InpSol_ImpTot.Text = Format(Val(InpSol_ImpGra.Text) + Val(InpSol_ImpNoGra.Text) + Val(InpSol_Igv.Text) + Val(InpSol_Redondeo.Text) + Val(InpSol_Otros.Text) + Val(InpSol_OtrosImp.Text) + Val(InpImp_BolVentaSol), "#######0.00")
'                    If Val(InpSol_ImpTot.Text) <> Format(Val(InpSol_ImpGra.Text) + Val(InpSol_ImpNoGra.Text) + Val(InpSol_Igv.Text) + Val(InpSol_Otros.Text) + Val(InpSol_OtrosImp.Text) + Val(InpImp_BolVentaSol), "#######0.00") Then
'                        InpSol_Redondeo.Text = Format(Val(InpSol_ImpTot.Text) - (Val(InpSol_ImpGra.Text) + Val(InpSol_ImpNoGra.Text) + Val(InpSol_Igv.Text)), "#######0.00")
'                    End If
'                End If
'            Case Else
'                InpSol_ImpTot.Text = Format(Val(InpSol_ImpGra.Text) + Val(InpSol_ImpNoGra.Text) + Val(InpSol_Igv.Text) + Val(InpSol_Redondeo.Text) + Val(InpSol_Otros.Text) + Val(InpSol_OtrosImp.Text) + Val(InpImp_BolVentaSol), "#######0.00")
'                If Val(InpSol_ImpTot.Text) <> Format(Val(InpSol_ImpGra.Text) + Val(InpSol_ImpNoGra.Text) + Val(InpSol_Igv.Text) + Val(InpSol_Otros.Text) + Val(InpSol_OtrosImp.Text) + Val(InpImp_BolVentaSol), "#######0.00") Then
'                    InpSol_Redondeo.Text = Format(Val(InpSol_ImpTot.Text) - (Val(InpSol_ImpGra.Text) + Val(InpSol_ImpNoGra.Text) + Val(InpSol_Igv.Text)), "#######0.00")
'                End If
'        End Select
End Select
End Sub

Private Sub InpSol_Otros_GotFocus()
    SelectionText ActiveControl
End Sub

Private Sub InpSol_Otros_KeyDown(KeyCode As Integer, Shift As Integer)
If Trim(InpSol_Otros.Text) <> "" Then
    If KeyCode = 13 Then FunctButt1.SetFocus
End If
End Sub

Private Sub InpSol_Otros_LostFocus()
Select Case sTipoMoneda
    Case "1"
        InpSol_ImpTot.Text = Format(Val(InpSol_Otros.Text), "#######0.00")
        
        InpDol_ImpTot.Text = 0
        InpDol_Otros.Text = 0
Case Else
        InpSol_ImpTot.Text = Format(Val(InpSol_Otros.Text), "#######0.00")
End Select
End Sub

Private Sub InpTipo_Cambio_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then SendKeys "{TAB}"
End Sub


Private Sub TxtCod_Anexo_KeyDown(KeyCode As Integer, Shift As Integer)
Dim rs As New ADODB.Recordset
If Trim(TxtCod_Anexo.Text) <> "" Then
    If KeyCode = 13 Then
        Busca_Anexo 1
            If Trim(TxtCod_Anexo.Text) <> "" Then
                    rs.Open "select * from CN_AnexosContables where cod_tipanex='" & Trim(txtCod_TipAne.Text) & "' and cod_anxo='" & Trim(TxtCod_Anexo.Text) & "'", cCONNECT, adOpenStatic
                    If rs.RecordCount Then
                        txtCod_TipIte.Text = RTrim(rs("Cod_TipIte"))
                        txtDes_TipIte.Text = DevuelveCampo("select des_tipite from CN_TipoItem where cod_tipIte='" & rs("Cod_TipIte") & "'", cCONNECT)
                    End If
                    Set rs = Nothing
            Else
                    txtDes_Anexo.SetFocus
            End If
    End If
Else
    txtDes_Anexo.SetFocus
End If
End Sub



Private Sub TxtCod_Moneda_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Busca_Moneda 1
    End If
End Sub

Private Sub txtCod_TipAne_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Busca_TipoAnexo 1
    End If
End Sub

Private Sub TxtCod_TipCan_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Busca_TiposCancelacion 1
    End If
End Sub

Private Sub txtCod_TipIte_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Busca_TipoItem 1
    InpSol_Otros.Text = "0.00"
    InpSol_ImpTot.Text = "0.00"
    InpDol_ImpTot.Text = "0.00"
    InpDol_Otros.Text = "0.00"
End If
End Sub


Private Sub txtDes_Anexo_KeyDown(KeyCode As Integer, Shift As Integer)
Dim rs As New ADODB.Recordset
Dim Mensaje As Variant
If KeyCode = 13 Then
    Busca_Anexo 2
    If Trim(TxtCod_Anexo.Text) <> "" Then
                rs.Open "select * from CN_AnexosContables where cod_tipanex='" & Trim(txtCod_TipAne.Text) & "' and cod_anxo='" & Trim(TxtCod_Anexo.Text) & "'", cCONNECT, adOpenStatic
                If rs.RecordCount Then
                    txtCod_TipIte.Text = rs("Cod_TipIte")
                    txtDes_TipIte.Text = DevuelveCampo("select des_tipite from CN_TipoItem where cod_tipIte='" & rs("Cod_TipIte") & "'", cCONNECT)
                End If
                Set rs = Nothing
    Else
        Mensaje = MsgBox("Proveedor no existe, ¿Desea crearlo?", vbYesNo)
        If Mensaje = vbNo Then
            txtDes_Anexo.SetFocus
        Else
            Call CmdProveedor_Click
        End If
    End If
End If
End Sub

Private Sub txtDes_Moneda_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Busca_Moneda 2
    End If
End Sub

Private Sub txtDes_TipAne_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Busca_TipoAnexo 2
    End If

End Sub

Private Sub TxtDes_TipCan_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Busca_TiposCancelacion 2
    End If
End Sub

Private Sub txtDes_TipDoc_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Busca_TipoDocu
    End If

End Sub

Private Sub txtDes_TipIte_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        SendKeys "{TAB}"
    End If

End Sub

Private Sub txtGlosa_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then
    If txtCod_Moneda.Text = "SOL" Then
        InpSol_Otros.SetFocus
    Else
        If txtCod_Moneda.Text = "USD" Then
            InpDol_Otros.SetFocus
        Else
            InpOtros_Otros.SetFocus
        End If
    End If
End If
'SendKeys "{TAB}"
End Sub

Private Sub txtNum_Docum_KeyPress(KeyAscii As Integer)
Dim Mensaje As String
If KeyAscii = 13 And txtNum_Docum.Text <> "" Then
    If sAccion = "I" Then
        strSQL = "select count(*) from cn_docum where cod_tipanex='" & txtCod_TipAne & "' and cod_anxo='" & TxtCod_Anexo & "' and cod_tipdoc='" & txtCod_TipDoc & "' and ser_docum='" & txtSer_Docum & "' and Num_Docum='" & txtNum_Docum & "'"
        If DevuelveCampo(strSQL, cCONNECT) > 0 Then
            MsgBox "Documento ya existe..¿Desea Modificarlo?", vbCritical
            txtNum_Docum.SetFocus
        Else
            txtCod_TipAne.SetFocus
        End If
    Else
        txtCod_TipAne.SetFocus
    End If
Else
    If KeyAscii <> vbKeyBack And KeyAscii <> vbKeyDelete Then
        If Not IsNumeric(Chr(KeyAscii)) Then
            KeyAscii = 0
        End If
    End If
End If
End Sub

Private Sub txtNUM_Ruc_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    If Trim(txtNum_Ruc.Text) = "" Then
        TxtCod_Anexo.SetFocus
    Else
        Call Busca_Ruc
    End If
    
End If
End Sub

Sub Busca_Ruc()
'Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset
With frmBusqGeneral3
    Set .oParent = Me
    .sQuery = "select RTRIM(num_ruc) as Ruc, RTRIM(Cod_Anxo) AS Cod_Anxo, rtrim(Des_anexo) as Descripcion From cn_anexoscontables where num_ruc like '" & txtNum_Ruc.Text & "%' and cod_tipanex ='" & txtCod_TipAne.Text & "' order by num_ruc"
    
    .Caption = "Buscar Ruc"
    .CARGAR_DATOS
    
    .gexLista.Columns("Ruc").Width = 1450
    .gexLista.Columns("Cod_anxo").Width = 850
    .gexLista.Columns("Descripcion").Width = 5000
    
    
    If .gexLista.RowCount > 1 Then
        .Show vbModal
        If Trim(Codigo) <> "" Then
            txtNum_Ruc.Text = Codigo
            TxtCod_Anexo.Text = Descripcion
            txtDes_Anexo.Text = TipoAdd
            inpFec_EmiDoc.SetFocus
            Codigo = "": Descripcion = "": TipoAdd = ""
        Else
            txtNum_Ruc.SetFocus
        End If
    Else
        txtNum_Ruc.Text = .gexLista.Value(.gexLista.Columns("Ruc").Index)
        TxtCod_Anexo.Text = .gexLista.Value(.gexLista.Columns("cod_Anxo").Index)
        txtDes_Anexo.Text = .gexLista.Value(.gexLista.Columns("Descripcion").Index)
        
        If RTrim(txtNum_Ruc) = "" Then
            txtNum_Ruc.SetFocus
        Else
            If inpFec_EmiDoc.Enabled = False Then
                InpFec_RegDoc.SetFocus
            Else
                inpFec_EmiDoc.SetFocus
            End If
        End If
                
    End If
End With
Unload frmBusqGeneral3
Set frmBusqGeneral3 = Nothing
Set rs = Nothing
End Sub


Private Sub TipoCambio()
Dim obj     As Object
Dim vbuff   As Variant

    Select Case sTipoMoneda
        ' Soles
        Case "1"
                InpFacEquMon.Text = 0
        Case "2"
                dTipoCambio = FixNulos(DevuelveCampo("SELECT isnull(tipo_Venta,0) FROM CN_TIPOCAMBIO WHERE FECHA = '" & inpFec_EmiDoc.Text & "'", cCONNECT), vbDouble)
                InpTipo_Cambio.Text = dTipoCambio
        Case ""
                dTipoCambio = FixNulos(DevuelveCampo("SELECT isnull(tipo_Venta,0) FROM CN_TIPOCAMBIO WHERE FECHA = '" & inpFec_EmiDoc.Text & "'", cCONNECT), vbDouble)
                InpTipo_Cambio.Text = dTipoCambio
    End Select
End Sub

Private Sub ControlGotFocus()
    If Not lValidRegistro Then
    End If
End Sub




Sub Datos_Moneda()
Dim rs As New ADODB.Recordset
On Error GoTo errMoneda
strSQL = "select Nom_Moneda, Flg_TipMonDoc as Tipo from tg_moneda where cod_moneda ='" & txtCod_Moneda.Text & "'"
Set rs = Nothing
rs.CursorLocation = adUseClient
rs.Open strSQL, cCONNECT
If rs.RecordCount > 0 Then
    txtDes_Moneda.Text = Trim(rs!Nom_Moneda)
    sTipoMoneda = rs!Tipo
End If
Set rs = Nothing
Exit Sub
errMoneda:
    Set rs = Nothing
    ErrorHandler err, "Moneda"
End Sub

Sub Busca_Usuario()
'Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset
With frmBusqGeneral3
    Set .oParent = Me
    .sQuery = "select cod_Usuario as Codigo, "
    
    .Caption = "Buscar Ruc"
    .CARGAR_DATOS
    
    .gexLista.Columns("Ruc").Width = 1450
    .gexLista.Columns("Cod_anxo").Width = 850
    .gexLista.Columns("Descripcion").Width = 5000
    
    
    If .gexLista.RowCount > 1 Then
        .Show vbModal
        If Trim(Codigo) <> "" Then
            txtNum_Ruc.Text = Codigo
            TxtCod_Anexo.Text = Descripcion
            txtDes_Anexo.Text = TipoAdd
            inpFec_EmiDoc.SetFocus
            Codigo = "": Descripcion = "": TipoAdd = ""
        Else
            txtNum_Ruc.SetFocus
        End If
    Else
        txtNum_Ruc.Text = .gexLista.Value(.gexLista.Columns("Ruc").Index)
        TxtCod_Anexo.Text = .gexLista.Value(.gexLista.Columns("cod_Anxo").Index)
        txtDes_Anexo.Text = .gexLista.Value(.gexLista.Columns("Descripcion").Index)
        
        If RTrim(txtNum_Ruc) = "" Then
            txtNum_Ruc.SetFocus
        Else
            inpFec_EmiDoc.SetFocus
        End If
                
    End If
End With
Unload frmBusqGeneral3
Set frmBusqGeneral3 = Nothing
Set rs = Nothing
End Sub

Private Sub txtSer_Docum_GotFocus()
SelectionText txtSer_Docum
End Sub

Private Sub txtSer_Docum_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 And txtSer_Docum.Text <> "" Then
    txtNum_Docum.SetFocus
Else
    If KeyAscii <> vbKeyBack And KeyAscii <> vbKeyDelete Then
        If Not IsNumeric(Chr(KeyAscii)) Then
            KeyAscii = 0
        End If
    End If
End If
End Sub

Private Sub TxtTipoDocSunat_KeyPress(KeyAscii As Integer)
sflag = "TIPODOCSUNAT"
If KeyAscii = 13 Then
    'txtCod_TipDoc.SetFocus
    If TxtTipoDocSunat.Text = "" Then
        Call Busca_TipoDocuSunat
        KeyAscii = 0
    Else
        txtCod_TipDoc.Text = DevuelveCampo("select cod_tipdoc from cn_tiposdocum where doc_sunat ='" & Trim(TxtTipoDocSunat.Text) & "'", cCONNECT)
        txtDes_TipDoc.Text = DevuelveCampo("select des_tipdoc from cn_tiposdocum where cod_tipdoc ='" & txtCod_TipDoc.Text & "'", cCONNECT)
        txtSer_Docum.SetFocus
    End If
End If
End Sub

Private Sub txtCod_TipDoc_KeyPress(KeyAscii As Integer)
sflag = "TIPODOC"
If KeyAscii = 13 Then
    Busca_TipoDocu
    
    If txtCod_TipDoc.Text = "" Then
        Call Busca_TipoDocu
        KeyAscii = 0
    Else
        txtCod_TipDoc.Text = DevuelveCampo("select cod_tipdoc from cn_tiposdocum where cod_tipdoc ='" & Trim(txtCod_TipDoc.Text) & "'", cCONNECT)
        txtDes_TipDoc.Text = DevuelveCampo("select des_tipdoc from cn_tiposdocum where cod_tipdoc ='" & txtCod_TipDoc.Text & "'", cCONNECT)
        txtSer_Docum.SetFocus
    End If
End If
End Sub


Sub Busca_TipoDocuSunat()
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me
oTipo.sQuery = "select rtrim(Doc_Sunat) as Codigo, rtrim(cod_TipDoc) as Tip_Doc, rtrim(Des_TipDoc) as Descripcion from cn_tiposdocum where Doc_Sunat<>'00' order by Doc_Sunat"

oTipo.Caption = "Buscar Documento"
oTipo.CARGAR_DATOS

oTipo.gexLista.Columns("Codigo").Width = 950
oTipo.gexLista.Columns("Tip_Doc").Width = 950
oTipo.gexLista.Columns("Descripcion").Width = 5200

If oTipo.gexLista.RowCount > 0 Then oTipo.Show vbModal

If Trim(Codigo) <> "" Then
    TxtTipoDocSunat = Codigo 'oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
    txtCod_TipDoc.Text = Descripcion 'oTipo.gexLista.Value(oTipo.gexLista.Columns("tip_doc").Index)
    txtDes_TipDoc.Text = TipoAdd
    txtSer_Docum.SetFocus
    Codigo = "": Descripcion = "": TipoAdd = ""
Else
    txtCod_TipDoc.SetFocus
End If
Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub


Sub Busca_TipoDocu()
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me
oTipo.sQuery = "select rtrim(Cod_TipDoc) as Codigo, rtrim(Des_TipDoc) as Descripcion from cn_tiposdocum order by Cod_tipdoc"

oTipo.Caption = "Buscar Documento"
oTipo.CARGAR_DATOS

oTipo.gexLista.Columns("Codigo").Width = 950
oTipo.gexLista.Columns("Descripcion").Width = 5200

If oTipo.gexLista.RowCount > 0 Then oTipo.Show vbModal

If Trim(Codigo) <> "" Then
    txtCod_TipDoc.Text = Codigo 'oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
    txtDes_TipDoc.Text = Descripcion 'oTipo.gexLista.Value(oTipo.gexLista.Columns("tip_doc").Index)
    txtSer_Docum.SetFocus
    Codigo = "": Descripcion = "": TipoAdd = ""
Else
    txtCod_TipDoc.SetFocus
End If
Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub

Private Sub InpOtros_Otros_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        
        InpOtr_ImpTot.Text = InpOtros_Otros.Text
        InpDol_Otros.Text = InpOtros_Otros.Text * Val(InpFacEquMon.Text)
        InpOtros_Otros_LostFocus
        InpDol_Otros_LostFocus
            FunctButt1.SetFocus
    End If
End Sub


Sub Busca_TipoAnexo(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me
If Tipo = 1 Then
    oTipo.sQuery = "select Cod_TipAnex as Codigo, Des_Tipanex as Descripcion from CN_TipoAnexoContable where Cod_TipAnex like '%" & Trim(txtCod_TipAne.Text) & "%'"
Else
    oTipo.sQuery = "select Cod_TipAnex as Codigo, Des_Tipanex as Descripcion from CN_TipoAnexoContable where Des_Tipanex like '%" & Trim(txtDes_TipAne.Text) & "%'"
End If

oTipo.Caption = "Buscar Tipo Anexo"
oTipo.CARGAR_DATOS

oTipo.gexLista.Columns("Codigo").Width = 900
oTipo.gexLista.Columns("Descripcion").Width = 2500


If oTipo.gexLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
End If

If Trim(Codigo) <> "" Then
    txtCod_TipAne.Text = Codigo
    txtDes_TipAne.Text = Descripcion
    
    Codigo = "": Descripcion = "": TipoAdd = ""
    txtNum_Ruc.SetFocus
End If
Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub


Sub Busca_Anexo(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me
If Tipo = 1 Then
    oTipo.sQuery = "select Cod_Anxo as Codigo, Des_Anexo as Descripcion from cn_anexoscontables where cod_tipanex = '" & txtCod_TipAne & "' AND Cod_Anxo  like '%" & Trim(TxtCod_Anexo.Text) & "%'"
Else
    oTipo.sQuery = "select Cod_Anxo  as Codigo, Des_Anexo as Descripcion from cn_anexoscontables where cod_tipanex = '" & txtCod_TipAne & "' AND Des_anexo like '%" & Trim(txtDes_Anexo.Text) & "%'"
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
End If

If Trim(Codigo) <> "" Then
    TxtCod_Anexo.Text = Codigo
    txtDes_Anexo.Text = Descripcion
    
    Codigo = "": Descripcion = "": TipoAdd = ""
    If inpFec_EmiDoc.Enabled And Me.Visible Then
        inpFec_EmiDoc.SetFocus
    End If
End If
Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub


Sub Busca_TiposCancelacion(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me
If Tipo = 1 Then
    oTipo.sQuery = "select Cod_TipCan as Codigo, Des_TipCan as Descripcion from CN_TiposdeCancelacion where Cod_Tipcan like '%" & Trim(TxtCod_TipCan.Text) & "%'"
Else
    oTipo.sQuery = "select Cod_TipCan as Codigo, Des_TipCan as Descripcion from CN_TiposdeCancelacion  where Des_TipCan like '%" & Trim(TxtDes_TipCan.Text) & "%'"
End If

oTipo.Caption = "Buscar TiposCancelación"
oTipo.CARGAR_DATOS

oTipo.gexLista.Columns("Codigo").Width = 900
oTipo.gexLista.Columns("Descripcion").Width = 2500


If oTipo.gexLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
End If

If Trim(Codigo) <> "" Then
    TxtCod_TipCan.Text = Codigo
    TxtDes_TipCan.Text = Descripcion
    
    Codigo = "": Descripcion = "": TipoAdd = ""
    txtCod_TipIte.SetFocus
End If
Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub

Sub Busca_TipoItem(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me
If Tipo = 1 Then
    oTipo.sQuery = "select Cod_TipIte as Codigo, Des_TipIte as Descripcion from cn_tipoitem where Cod_TipIte  like '%" & Trim(txtCod_TipIte.Text) & "%'"
Else
    oTipo.sQuery = "select Cod_TipIte as Codigo, Des_TipIte as Descripcion from cn_tipoitem where Des_TipIte  like '%" & Trim(txtDes_TipIte.Text) & "%'"
End If

oTipo.Caption = "Buscar Tipo Item"
oTipo.CARGAR_DATOS

oTipo.gexLista.Columns("Codigo").Width = 900
oTipo.gexLista.Columns("Descripcion").Width = 2500


If oTipo.gexLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
End If

If Trim(Codigo) <> "" Then
    txtCod_TipIte.Text = Codigo
    txtDes_TipIte.Text = Descripcion
    
    Codigo = "": Descripcion = "": TipoAdd = ""
    SendKeys "{TAB}"
    
End If
Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub


Sub Busca_Moneda(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me
If Tipo = 1 Then
    oTipo.sQuery = "select Cod_Moneda as Codigo, Nom_Moneda as Descripcion , Flg_tipmondoc as TipoAdd from tg_moneda where Cod_moneda like '%" & Trim(txtCod_Moneda.Text) & "%'"
Else
    oTipo.sQuery = "select Cod_Moneda as Codigo, Nom_moneda as Descripcion , Flg_tipmondoc as TipoAdd  from tg_moneda where Nom_Moneda like '%" & Trim(txtDes_Moneda.Text) & "%'"
End If

oTipo.Caption = "Buscar Moneda"
oTipo.CARGAR_DATOS

oTipo.gexLista.Columns("Codigo").Width = 900
oTipo.gexLista.Columns("Descripcion").Width = 2500


If oTipo.gexLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    TipoAdd = oTipo.gexLista.Value(oTipo.gexLista.Columns("TipoAdd").Index)
End If

If Trim(Codigo) <> "" Then
    txtCod_Moneda.Text = Codigo
    txtDes_Moneda.Text = Descripcion
    sTipoMoneda = TipoAdd
    Codigo = "": Descripcion = "": TipoAdd = ""
    TipoCambio
    InpTipo_Cambio.SetFocus
    
End If
Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub


Private Sub TxtCod_AreaResponsable_KeyPress(KeyAscii As Integer)
TxtDes_AreaResponsable.Text = ""

If KeyAscii = 13 Then
    If Trim(TxtCod_AreaResponsable.Text) = "" Then
        Call Busca_AreaResponsable(1)
    Else
        TxtDes_AreaResponsable.Text = DevuelveCampo("select des_arearesponsable from cn_areasresponsables where cod_arearesponsable ='" & TxtCod_AreaResponsable.Text & "' and flg_estadoUbicacion='A'", cCONNECT)
        If RTrim(TxtDes_AreaResponsable.Text) = "" Then
            Aviso "AREA RESPONSABLE INEXISTENTE", 2
            TxtCod_AreaResponsable.SetFocus
            Exit Sub
        Else
            SendKeys "{TAB}"
            SendKeys "{TAB}"
        End If
    End If
End If
End Sub


Sub Busca_AreaResponsable(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me
If Tipo = 1 Then
    oTipo.sQuery = "select Cod_AreaResponsable as Codigo, Des_AreaResponsable as Descripcion  from CN_AreasResponsables where flg_estadoUbicacion='A'"
Else
    oTipo.sQuery = "select Cod_AreaResponsable as Codigo, Des_AreaResponsable as Descripcion  from CN_AreasResponsables where des_arearesponsable like '%" & Trim(TxtDes_AreaResponsable.Text) & "%' and flg_estadoUbicacion='A'"
End If

oTipo.Caption = "Buscar Area"
oTipo.CARGAR_DATOS

oTipo.gexLista.Columns("Codigo").Width = 900
oTipo.gexLista.Columns("Descripcion").Width = 2500

If oTipo.gexLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
End If

If Trim(Codigo) <> "" Then
    TxtCod_AreaResponsable = Codigo 'oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
    TxtDes_AreaResponsable.Text = Descripcion 'oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    Codigo = "": Descripcion = "": TipoAdd = ""
    SendKeys "{TAB}"
    SendKeys "{TAB}"
End If

Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub


