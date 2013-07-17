VERSION 5.00
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "NumBox.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmMovimientos 
   Caption         =   "Movimiento Contable"
   ClientHeight    =   9285
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7200
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9285
   ScaleWidth      =   7200
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraData1 
      Height          =   1800
      Left            =   30
      TabIndex        =   26
      Top             =   -15
      Width           =   7110
      Begin VB.TextBox TxtNum_Registro 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Left            =   3405
         TabIndex        =   57
         Top             =   600
         Width           =   645
      End
      Begin VB.TextBox TxtCod_SubDiario 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1110
         TabIndex        =   56
         Top             =   210
         Width           =   495
      End
      Begin VB.TextBox TxtDes_SubDiario 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1710
         TabIndex        =   55
         Top             =   210
         Width           =   5280
      End
      Begin VB.TextBox TxtAno 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1110
         TabIndex        =   54
         Top             =   585
         Width           =   735
      End
      Begin VB.TextBox TxtPeriodo 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1950
         TabIndex        =   53
         Top             =   585
         Width           =   375
      End
      Begin VB.TextBox txtCuenta 
         Height          =   285
         Left            =   1110
         TabIndex        =   0
         Top             =   1380
         Width           =   1290
      End
      Begin VB.TextBox txtDes_Cuenta 
         Height          =   300
         Left            =   2490
         TabIndex        =   1
         Top             =   1380
         Width           =   4485
      End
      Begin VB.TextBox txtSEcuencia 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Left            =   1110
         TabIndex        =   27
         Top             =   975
         Width           =   735
      End
      Begin MSComCtl2.DTPicker DTPFecha 
         Height          =   300
         Left            =   4800
         TabIndex        =   58
         Top             =   600
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   529
         _Version        =   393216
         Enabled         =   0   'False
         Format          =   108396545
         CurrentDate     =   38325
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         Caption         =   "Nro Asiento"
         Height          =   195
         Left            =   2415
         TabIndex        =   62
         Top             =   660
         Width           =   825
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         Caption         =   "SubDiario"
         Height          =   195
         Left            =   105
         TabIndex        =   61
         Top             =   240
         Width           =   690
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         Caption         =   "Año/Período"
         Height          =   195
         Left            =   120
         TabIndex        =   60
         Top             =   645
         Width           =   930
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         Caption         =   "Fecha"
         Height          =   195
         Left            =   4125
         TabIndex        =   59
         Top             =   675
         Width           =   450
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta"
         Height          =   195
         Left            =   120
         TabIndex        =   29
         Top             =   1425
         Width           =   510
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Secuencia"
         Height          =   195
         Left            =   90
         TabIndex        =   28
         Top             =   1005
         Width           =   765
      End
   End
   Begin VB.Frame fraData3 
      Height          =   1260
      Left            =   30
      TabIndex        =   49
      Top             =   7395
      Width           =   7095
      Begin VB.TextBox txtAnalisisAdicional 
         Height          =   285
         Left            =   1125
         TabIndex        =   24
         Top             =   780
         Width           =   2565
      End
      Begin VB.TextBox txtDes_CenCosto 
         Height          =   300
         Left            =   2490
         TabIndex        =   23
         Top             =   285
         Width           =   4485
      End
      Begin VB.TextBox txtCod_CenCosto 
         Height          =   285
         Left            =   1125
         TabIndex        =   22
         Top             =   285
         Width           =   1290
      End
      Begin VB.Label Label15 
         Caption         =   "Análisis Adicional"
         Height          =   450
         Left            =   150
         TabIndex        =   51
         Top             =   720
         Width           =   795
      End
      Begin VB.Label Label14 
         Caption         =   "Centro Costos"
         Height          =   450
         Left            =   150
         TabIndex        =   50
         Top             =   225
         Width           =   795
      End
   End
   Begin VB.Frame Frame4 
      Height          =   1005
      Left            =   30
      TabIndex        =   43
      Top             =   1800
      Width           =   7110
      Begin VB.TextBox txtNum_Ruc 
         Height          =   285
         Left            =   1125
         TabIndex        =   2
         Top             =   225
         Width           =   1290
      End
      Begin VB.TextBox txtDes_Anexo 
         Height          =   285
         Left            =   2460
         TabIndex        =   3
         Top             =   225
         Width           =   4485
      End
      Begin VB.TextBox txtCod_Anxo 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1620
         TabIndex        =   5
         Top             =   585
         Width           =   705
      End
      Begin VB.TextBox txtCod_TipAnex 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1125
         TabIndex        =   4
         Top             =   600
         Width           =   345
      End
      Begin VB.Label Label6 
         Caption         =   "R.U.C./ Análisis"
         Height          =   390
         Left            =   120
         TabIndex        =   45
         Top             =   195
         Width           =   840
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Anexo"
         Height          =   195
         Left            =   120
         TabIndex        =   44
         Top             =   660
         Width           =   450
      End
   End
   Begin VB.Frame fraData4 
      Height          =   2415
      Left            =   30
      TabIndex        =   37
      Top             =   4965
      Width           =   7095
      Begin VB.TextBox txtTipo_Cambio_Otros 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1125
         TabIndex        =   14
         Top             =   1065
         Width           =   1065
      End
      Begin VB.TextBox txtGlosa 
         Height          =   285
         Left            =   1125
         TabIndex        =   21
         Top             =   1965
         Width           =   5790
      End
      Begin VB.TextBox txtDebeOtros 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   3720
         TabIndex        =   19
         Text            =   "0"
         Top             =   1500
         Width           =   1230
      End
      Begin VB.TextBox txtHaberOtros 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   5010
         TabIndex        =   20
         Text            =   "0"
         Top             =   1485
         Width           =   1230
      End
      Begin VB.TextBox txtTipo_Cambio 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1125
         TabIndex        =   13
         Top             =   660
         Width           =   1065
      End
      Begin VB.TextBox txtDebeDol 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   3735
         TabIndex        =   17
         Text            =   "0"
         Top             =   1035
         Width           =   1230
      End
      Begin VB.TextBox txtHaberDol 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   5010
         TabIndex        =   18
         Text            =   "0"
         Top             =   1035
         Width           =   1230
      End
      Begin VB.TextBox Text15 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   5010
         TabIndex        =   40
         Text            =   "HABER"
         Top             =   240
         Width           =   1230
      End
      Begin VB.TextBox Text16 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   3735
         TabIndex        =   39
         Text            =   "DEBE"
         Top             =   240
         Width           =   1230
      End
      Begin VB.TextBox txtHaberSol 
         Alignment       =   1  'Right Justify
         Height          =   300
         Left            =   5010
         TabIndex        =   16
         Text            =   "0"
         Top             =   585
         Width           =   1230
      End
      Begin VB.TextBox txtDebeSol 
         Alignment       =   1  'Right Justify
         Height          =   300
         Left            =   3735
         TabIndex        =   15
         Text            =   "0"
         Top             =   585
         Width           =   1230
      End
      Begin VB.TextBox txtCod_Moneda 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1125
         TabIndex        =   11
         Top             =   255
         Width           =   540
      End
      Begin VB.TextBox txtNom_Moneda 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1695
         TabIndex        =   12
         Top             =   255
         Width           =   1620
      End
      Begin VB.Label Label24 
         Caption         =   "Tipo Cambio Otra Moneda"
         Height          =   600
         Left            =   135
         TabIndex        =   70
         Top             =   1020
         Width           =   990
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "Glosa"
         Height          =   195
         Left            =   150
         TabIndex        =   52
         Top             =   2025
         Width           =   405
      End
      Begin VB.Label Label12 
         Caption         =   "Importe Otros"
         Height          =   255
         Left            =   2565
         TabIndex        =   47
         Top             =   1560
         Width           =   975
      End
      Begin VB.Label Label4 
         Caption         =   "Tipo Cambio Dólares"
         Height          =   435
         Left            =   135
         TabIndex        =   46
         Top             =   615
         Width           =   960
      End
      Begin VB.Label Label2 
         Caption         =   "Importe Soles"
         Height          =   255
         Left            =   2565
         TabIndex        =   42
         Top             =   630
         Width           =   1065
      End
      Begin VB.Label Label3 
         Caption         =   "Importe Dólares"
         Height          =   300
         Left            =   2565
         TabIndex        =   41
         Top             =   1080
         Width           =   1125
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Moneda"
         Height          =   195
         Left            =   135
         TabIndex        =   38
         Top             =   300
         Width           =   585
      End
   End
   Begin VB.Frame fraData2 
      Height          =   2100
      Left            =   30
      TabIndex        =   30
      Top             =   2835
      Width           =   7095
      Begin VB.TextBox txtNom_Moneda_Asociada 
         Enabled         =   0   'False
         Height          =   285
         Left            =   5430
         TabIndex        =   72
         Top             =   1725
         Width           =   1455
      End
      Begin VB.TextBox txtCod_Moneda_Asociada 
         Enabled         =   0   'False
         Height          =   285
         Left            =   4920
         TabIndex        =   71
         Top             =   1725
         Width           =   450
      End
      Begin VB.TextBox txtSec_Corre 
         Enabled         =   0   'False
         Height          =   300
         Left            =   3735
         TabIndex        =   67
         Top             =   1710
         Width           =   435
      End
      Begin VB.TextBox txtNum_Corre 
         Enabled         =   0   'False
         Height          =   300
         Left            =   1125
         TabIndex        =   66
         Top             =   1710
         Width           =   1800
      End
      Begin VB.TextBox txtCod_TipoOri 
         Enabled         =   0   'False
         Height          =   300
         Left            =   4950
         TabIndex        =   64
         Top             =   270
         Width           =   375
      End
      Begin VB.TextBox txtDes_TipoOri 
         Enabled         =   0   'False
         Height          =   300
         Left            =   5385
         TabIndex        =   63
         Top             =   270
         Width           =   1530
      End
      Begin VB.TextBox txtDoc_Sunat 
         Height          =   285
         Left            =   1125
         TabIndex        =   6
         Top             =   780
         Width           =   495
      End
      Begin VB.TextBox txtDes_TipDoc 
         Height          =   285
         Left            =   1770
         TabIndex        =   7
         Top             =   780
         Width           =   2415
      End
      Begin VB.TextBox txtNum_Docum 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2400
         TabIndex        =   9
         Top             =   1200
         Width           =   1755
      End
      Begin VB.TextBox txtSer_Docum 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1125
         TabIndex        =   8
         Top             =   1230
         Width           =   495
      End
      Begin VB.CommandButton cmdNuevoDocum 
         Caption         =   "Nuevo Documento"
         Height          =   315
         Left            =   4275
         TabIndex        =   33
         Top             =   765
         Width           =   1830
      End
      Begin VB.OptionButton optCtaCteSistemaAdministrativo 
         Caption         =   "Obtener Documento del Sist. Administrativo "
         Height          =   405
         Left            =   105
         TabIndex        =   32
         Top             =   240
         Value           =   -1  'True
         Width           =   2355
      End
      Begin VB.OptionButton optDocumentoContable 
         Caption         =   "Documento &Contable"
         Height          =   405
         Left            =   2490
         TabIndex        =   31
         Top             =   225
         Width           =   1815
      End
      Begin NumBoxProject.NumBox txtFec_VenDoc 
         Height          =   300
         Left            =   4950
         TabIndex        =   10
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
      Begin VB.Label Label25 
         Caption         =   "Moneda Docum"
         Height          =   390
         Left            =   4290
         TabIndex        =   73
         Top             =   1665
         Width           =   615
      End
      Begin VB.Label Label23 
         Caption         =   "Sec. Correlativo"
         Height          =   390
         Left            =   2955
         TabIndex        =   69
         Top             =   1635
         Width           =   780
      End
      Begin VB.Label Label22 
         Caption         =   "Num. Correlativo"
         Height          =   375
         Left            =   120
         TabIndex        =   68
         Top             =   1635
         Width           =   900
      End
      Begin VB.Label Label21 
         Caption         =   "Tipo Origen"
         Height          =   450
         Left            =   4425
         TabIndex        =   65
         Top             =   180
         Width           =   795
      End
      Begin VB.Label Label13 
         Caption         =   "Fecha Vencim"
         Height          =   375
         Left            =   4305
         TabIndex        =   48
         Top             =   1200
         Width           =   600
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Documento"
         Height          =   195
         Left            =   120
         TabIndex        =   36
         Top             =   840
         Width           =   825
      End
      Begin VB.Label Label9 
         Caption         =   "Serie Docum"
         Height          =   375
         Left            =   120
         TabIndex        =   35
         Top             =   1185
         Width           =   630
      End
      Begin VB.Label Label10 
         Caption         =   "Número Docum"
         Height          =   375
         Left            =   1770
         TabIndex        =   34
         Top             =   1200
         Width           =   615
      End
   End
   Begin FunctionsButtons.FunctButt acbOkCancel 
      Height          =   525
      Left            =   2438
      TabIndex        =   25
      Top             =   8745
      Width           =   2325
      _ExtentX        =   4101
      _ExtentY        =   926
      Custom          =   $"frmMovimientos.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1100
      ControlHeigth   =   500
      ControlSeparator=   80
   End
End
Attribute VB_Name = "frmMovimientos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public bFlg_ConversionMoneda As Boolean
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public oParent As Object
Public sACCION As String
Public dNum_Transaccion As Long
Public sAno As String
Public speriodo As String
Public sCod_TipoDiario As String
Public dNum_Registro As Long
Public sFec_Comprob As String
Public sCod_tipdoc   As String
Public sFlg_Anticipos  As String
Public sFlg_Cancela_Debe_Haber As String
Public sFlg_TipMondoc As String
Public sFlg_DebeHaber  As String
Public dImportePendienteDocum As Double
Public dImporteTotalDocum As Double
Public bNuevo  As Boolean

Dim sExigeCenCosto As String
Dim sExigeAnexoContable As String
Dim sExigeDocumento As String
Dim sExigeFecVencimiento As String
Dim sFlg_CenCosto_Asociado_Cuenta  As String
Dim sFlg_CtaCte As String

Dim sFlg_Exige_CCosto_PlanCta As String
Dim Flgg As String


Private Sub acbOkCancel_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Grabar
        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Private Sub dtpFec_EmiDoc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        txtDebeSol.SetFocus
    End If
End Sub


Private Sub Form_Load()
    txtCod_TipAnex = "P"
    sFlg_CenCosto_Asociado_Cuenta = DevuelveCampo("SELECT Flg_CenCosto_Asociado_Cuenta FROM CN_Control_Adicional ", cCONNECT)
    
    If sFlg_CenCosto_Asociado_Cuenta = "S" Then
        txtCod_CenCosto.Enabled = False
        txtDes_CenCosto.Enabled = False
    End If
    
    sFlg_Exige_CCosto_PlanCta = DevuelveCampo("SELECT Flg_Exige_CCosto_PlanCta FROM CN_Control ", cCONNECT)
    
End Sub

Private Sub optCtaCteSistemaAdministrativo_Click()
        txtSer_Docum.Enabled = False
        txtNum_Docum.Enabled = False
        txtCod_Moneda_Asociada.Enabled = False
        txtNom_Moneda_Asociada.Enabled = False
        txtCod_Moneda_Asociada.Text = ""
        txtNom_Moneda_Asociada.Text = ""
        txtSer_Docum.Text = ""
        txtNum_Docum.Text = ""
        txtNum_Corre.Text = ""
        txtSec_Corre.Text = ""
        txtCod_TipoOri.Text = ""
        txtDes_TipoOri.Text = ""
End Sub

Private Sub optDocumentoContable_Click()
        txtSer_Docum.Enabled = True
        txtNum_Docum.Enabled = True
        
        If sFlg_CtaCte = "S" Then
        
            txtCod_Moneda_Asociada.Enabled = True
            txtNom_Moneda_Asociada.Enabled = True
            
            txtCod_Moneda_Asociada.Text = ""
            txtNom_Moneda_Asociada.Text = ""
        End If
        
        txtSer_Docum.Text = ""
        txtNum_Docum.Text = ""
        txtNum_Corre.Text = ""
        txtSec_Corre.Text = ""
        txtCod_TipoOri.Text = ""
        txtDes_TipoOri.Text = ""
        If Me.Visible And Me.txtDoc_Sunat.Enabled Then
            Me.txtDoc_Sunat.SetFocus
        End If
        
        If sFlg_CtaCte = "S" Then
            If Left(txtCuenta.Text, 2) = "42" Or Left(txtCuenta.Text, 2) = "43" Or Left(txtCuenta.Text, 2) = "46" Then
                txtCod_TipoOri = "CO"
            End If
            If Left(txtCuenta.Text, 2) = "12" Or Left(txtCuenta.Text, 2) = "13" Or Left(txtCuenta.Text, 2) = "19" Then
                txtCod_TipoOri = "VN"
            End If
            txtDes_TipoOri = DevuelveCampo("SELECT DES_TIPOORI FROM Cn_Tipo_Origen WHERE COD_TIPOORI = '" & txtCod_TipoOri.Text & "'", cCONNECT)
        End If
End Sub

Private Sub txtAnalisisAdicional_KeyDown(KeyCode As Integer, Shift As Integer)
RepetirDatoAlmacenado ActiveControl, KeyCode
End Sub

Private Sub txtAnalisisAdicional_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
        SendKeys "{TAB}"
    End If
    
End Sub

Private Sub txtCod_Anxo_KeyDown(KeyCode As Integer, Shift As Integer)
RepetirDatoAlmacenado ActiveControl, KeyCode
End Sub

Private Sub txtCod_Anxo_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtCod_CenCosto_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
      If sFlg_Exige_CCosto_PlanCta = "S" Then
         SendKeys "{TAB}"
         SendKeys "{TAB}"
      Else
        If Trim(txtCod_CenCosto.Text) = "" Then
           Call Muestra_CentroCostos(3)
        Else
           Call Muestra_CentroCostos(1)
        End If
      End If
    End If
End Sub

Private Sub txtCod_Moneda_KeyDown(KeyCode As Integer, Shift As Integer)
RepetirDatoAlmacenado ActiveControl, KeyCode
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

Sub MUESTRA_MONEDAS(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                strSQL = "SELECT NOM_MONEDA from TG_MONEDA where COD_MONEDA = '" & txtCod_Moneda.Text & "' and Flg_Registro_Contable = 'S'"
                txtNom_Moneda.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                strSQL = "SELECT FLG_TIPMONDOC from TG_MONEDA where COD_MONEDA = '" & txtCod_Moneda.Text & "' and Flg_Registro_Contable = 'S' "
                sFlg_TipMondoc = Trim(DevuelveCampo(strSQL, cCONNECT))
                
                'dtpFec_RegDoc.SetFocus
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción , Flg_TipMondoc as TipoAdd FROM TG_MONEDA  WHERE Flg_Registro_Contable = 'S' and NOM_MONEDA LIKE '" & Trim(txtNom_Moneda.Text) & "%'"
                Else
                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción , Flg_TipMondoc as TipoAdd FROM TG_MONEDA WHERE Flg_Registro_Contable = 'S' ORDER BY 1 "
                End If
                
                oTipo.CARGAR_DATOS
                oTipo.Show 1
                If Codigo <> "" Then
                    txtCod_Moneda.Text = Trim(Codigo)
                    txtNom_Moneda.Text = Trim(Descripcion)
                    sFlg_TipMondoc = Trim(TipoAdd)
                    'dtpFec_RegDoc.SetFocus
                End If
                Codigo = "": Descripcion = ""
                Set oTipo = Nothing
                Set Rs = Nothing
    End Select
    If optDocumentoContable.Value = False Then
        txtCod_Moneda_Asociada.Text = txtCod_Moneda
        txtNom_Moneda_Asociada.Text = txtNom_Moneda
    End If
    
    SETCAMPO
End Sub

Private Sub txtCod_TipAnex_KeyDown(KeyCode As Integer, Shift As Integer)
RepetirDatoAlmacenado ActiveControl, KeyCode
End Sub

Private Sub txtCod_TipAnex_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtCuenta_GotFocus()
    SelectionText txtCuenta
End Sub

Private Sub txtCuenta_KeyDown(KeyCode As Integer, Shift As Integer)
RepetirDatoAlmacenado ActiveControl, KeyCode
If KeyCode = 40 Then
        txtDes_Cuenta.SetFocus
End If

End Sub

Private Sub txtCuenta_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
        If RTrim(txtCuenta.Text) = "" Then
            BUSCA_CUENTACONTABLE 3
        Else
            BUSCA_CUENTACONTABLE 1
        End If
    End If
End Sub


Private Sub BUSCA_CUENTACONTABLE(Tipo As Integer)
On Error GoTo errx
Dim strSQL  As String

    Select Case Tipo
    Case 1:
        strSQL = "SELECT cod_ctacont as 'Código', des_ctacont as 'Descripción' " & _
                 "FROM CN_PLANCONTABLE WHERE ANO = '" & TxtAno.Text & "' AND COD_CTACONT like '" & Trim(txtCuenta.Text) & "%' ORDER BY COD_CTACONT "
                
    Case 2, 3:
            strSQL = "SELECT cod_ctacont AS 'Código', " & _
            " des_ctacont as 'Descripción' " & _
            "FROM CN_PLANCONTABLE " & _
            "WHERE ANO = '" & TxtAno.Text & "' AND des_ctacont  LIKE '%" & Trim(Me.txtDes_Cuenta.Text) _
            & "%' AND TIP_ORDEN = 'D' ORDER BY 2"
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
            If txtNum_Ruc.Enabled Then
                'txtNum_Ruc.SetFocus
            Else
                'txtDebeSol.SetFocus
            End If
            
            Codigo = "": Descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    
    sExigeCenCosto = DevuelveCampo("SELECT Flg_ExigeCentro_Costo  FROM  CN_PLANCONTABLE WHERE ANO = '" & TxtAno.Text & "' AND COD_CTACONT = '" & txtCuenta.Text & "'", cCONNECT)
    sExigeAnexoContable = DevuelveCampo("SELECT Flg_ExigeAnexo FROM  CN_PLANCONTABLE WHERE ANO = '" & TxtAno.Text & "' AND COD_CTACONT = '" & txtCuenta.Text & "'", cCONNECT)
    sExigeDocumento = DevuelveCampo("SELECT Flg_ExigeDocumento FROM  CN_PLANCONTABLE WHERE ANO = '" & TxtAno.Text & "' AND COD_CTACONT = '" & txtCuenta.Text & "'", cCONNECT)
    sExigeFecVencimiento = DevuelveCampo("SELECT Flg_ExigeFec_VenDoc FROM  CN_PLANCONTABLE WHERE ANO = '" & TxtAno.Text & "' AND COD_CTACONT = '" & txtCuenta.Text & "'", cCONNECT)
    sFlg_CtaCte = DevuelveCampo("SELECT flg_ctacte_docum FROM  CN_PLANCONTABLE WHERE ANO = '" & TxtAno.Text & "' AND COD_CTACONT = '" & txtCuenta.Text & "'", cCONNECT)
    
    If sExigeCenCosto = "S" Then

        If sFlg_CenCosto_Asociado_Cuenta = "S" Then
            txtCod_CenCosto.Text = DevuelveCampo("SELECT COD_CENCOSTO FROM  CN_PLANCONTABLE WHERE ANO = '" & TxtAno.Text & "' AND COD_CTACONT = '" & txtCuenta.Text & "'", cCONNECT)
            txtDes_CenCosto.Text = DevuelveCampo("SELECT DES_CENCOSTO FROM CN_CentroCostos WHERE ANO = '" & TxtAno.Text & "' AND COD_CENCOSTO = '" & txtCod_CenCosto & "'", cCONNECT)
        End If
    End If
    
    If sACCION = "I" Then
        If sFlg_CenCosto_Asociado_Cuenta <> "S" Then
            txtCod_CenCosto.Enabled = UCase(sExigeCenCosto) = "S"
            txtDes_CenCosto.Enabled = UCase(sExigeCenCosto) = "S"
        End If
        txtFec_VenDoc.Enabled = UCase(sExigeFecVencimiento) = "S"
        txtNum_Ruc.Enabled = UCase(sExigeAnexoContable) = "S"
        txtDes_Anexo.Enabled = UCase(sExigeAnexoContable) = "S"
        txtCod_Anxo.Enabled = UCase(sExigeAnexoContable) = "S"
        txtCod_TipAnex.Enabled = UCase(sExigeAnexoContable) = "S"
        
        txtCod_TipAnex.Enabled = UCase(sExigeAnexoContable) = "S"
        txtCod_Anxo.Enabled = UCase(sExigeAnexoContable) = "S"
        
    End If
    
    If Tipo = 1 Then
        SendKeys "{TAB}"
        SendKeys "{TAB}"
    Else
        SendKeys "{TAB}"
    End If
    
    Exit Sub
    
errx:
    errores err.Number
End Sub



Private Sub txtDebeDol_GotFocus()
    SelectionText txtDebeDol
End Sub

Private Sub txtDebeDol_KeyDown(KeyCode As Integer, Shift As Integer)
RepetirDatoAlmacenado ActiveControl, KeyCode
End Sub

Private Sub txtDebeDol_LostFocus()
    If RTrim(txtDebeDol) = "" Then txtDebeDol = 0
End Sub

Private Sub txtDebeOtros_KeyDown(KeyCode As Integer, Shift As Integer)
RepetirDatoAlmacenado ActiveControl, KeyCode
End Sub

Private Sub txtDebeOtros_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
        If Val(txtDebeOtros.Text) > 0 Then
            If bFlg_ConversionMoneda = True Then
                txtDebeDol.Text = Round(txtDebeOtros.Text / txtTipo_Cambio_Otros.Text, 2)
                txtHaberDol.Text = 0
                txtDebeSol.Text = Round(txtDebeDol.Text * txtTipo_Cambio.Text, 2)
            End If
            txtHaberOtros.SetFocus
        End If
    Else
        If bFlg_ConversionMoneda = True Then
            txtHaberOtros.Text = "0"
            txtHaberDol.Text = "0"
            txtHaberSol.Text = "0"
        End If
    End If
    
End Sub

Private Sub txtDebeOtros_LostFocus()
    If RTrim(txtDebeOtros) = "" Then txtDebeOtros = 0
End Sub

Private Sub txtDebeSol_GotFocus()
    SelectionText txtDebeSol
End Sub

Private Sub txtDebeSol_KeyDown(KeyCode As Integer, Shift As Integer)
RepetirDatoAlmacenado ActiveControl, KeyCode
End Sub

Private Sub txtDebeSol_LostFocus()
    If RTrim(txtDebeSol) = "" Then txtDebeSol = 0
End Sub

Private Sub txtDes_Anexo_KeyDown(KeyCode As Integer, Shift As Integer)
RepetirDatoAlmacenado ActiveControl, KeyCode
End Sub

Private Sub txtDes_Anexo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Busca_Ruc 2
    End If
End Sub

Private Sub txtDes_CenCosto_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
      If sFlg_Exige_CCosto_PlanCta = "S" Then
         SendKeys "{TAB}"
         SendKeys "{TAB}"
      Else
        If Trim(txtDes_CenCosto.Text) = "" Then
           Call Muestra_CentroCostos(3)
        Else
           Call Muestra_CentroCostos(2)
        End If
      End If
    End If
End Sub

Private Sub txtDes_Cuenta_KeyDown(KeyCode As Integer, Shift As Integer)
RepetirDatoAlmacenado ActiveControl, KeyCode
End Sub

Private Sub txtDes_Cuenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        BUSCA_CUENTACONTABLE 3
    End If
End Sub

Private Sub txtDes_TipDoc_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
       SendKeys "{TAB}"
    End If
End Sub

Private Sub txtDoc_Sunat_KeyDown(KeyCode As Integer, Shift As Integer)
    RepetirDatoAlmacenado ActiveControl, KeyCode
End Sub



Private Sub txtGlosa_KeyDown(KeyCode As Integer, Shift As Integer)
RepetirDatoAlmacenado ActiveControl, KeyCode
End Sub

Private Sub txtGlosa_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
       SendKeys "{TAB}"
    End If
End Sub

Private Sub txtHaberDol_GotFocus()
    SelectionText txtHaberDol
End Sub

Private Sub txtHaberDol_KeyDown(KeyCode As Integer, Shift As Integer)
RepetirDatoAlmacenado ActiveControl, KeyCode
End Sub

Private Sub txtHaberDol_LostFocus()
    If RTrim(txtHaberDol) = "" Then txtHaberDol = 0
End Sub

Private Sub txtHaberOtros_KeyDown(KeyCode As Integer, Shift As Integer)
RepetirDatoAlmacenado ActiveControl, KeyCode
End Sub

Private Sub txtHaberOtros_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
       If txtHaberOtros.Text > 0 Then
            If bFlg_ConversionMoneda = True Then
                txtHaberDol.Text = Round(txtHaberOtros.Text / txtTipo_Cambio_Otros.Text, 2)
                txtHaberSol.Text = Round(txtHaberDol.Text * txtTipo_Cambio.Text, 2)
                'txtGlosa.SetFocus
            End If
            txtGlosa.SetFocus
        Else
            'txtGlosa.SetFocus
            txtGlosa.SetFocus
        End If
    Else
        If bFlg_ConversionMoneda = True Then
            txtDebeDol = 0
            txtDebeSol = 0
            txtDebeOtros = 0
        End If
    End If
End Sub

Private Sub txtHaberOtros_LostFocus()
    If RTrim(txtHaberOtros) = "" Then txtHaberOtros = 0
End Sub

Private Sub txtHaberSol_GotFocus()
    SelectionText txtHaberSol
End Sub

Private Sub txtHaberSol_KeyDown(KeyCode As Integer, Shift As Integer)
RepetirDatoAlmacenado ActiveControl, KeyCode
End Sub



Private Sub txtHaberSol_LostFocus()
If RTrim(txtHaberSol) = "" Then txtHaberSol = 0
End Sub

Private Sub txtNum_Docum_KeyDown(KeyCode As Integer, Shift As Integer)
    RepetirDatoAlmacenado ActiveControl, KeyCode
End Sub

Private Sub txtNum_Docum_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
        If optDocumentoContable.Value Then
            Flgg = "*"
            Call Busca_TipoDocuSunat
        End If
        If txtCod_Moneda.Enabled Then
            If txtCod_Moneda_Asociada.Enabled Then
                txtCod_Moneda_Asociada.SetFocus
            Else
                txtCod_Moneda.SetFocus
            End If
        End If
    End If
End Sub

Private Sub txtNum_Ruc_KeyDown(KeyCode As Integer, Shift As Integer)
RepetirDatoAlmacenado ActiveControl, KeyCode
End Sub

Private Sub txtNum_Ruc_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    If txtNum_Ruc.Text = "" Then
        txtCod_TipAnex.Text = ""
        txtCod_Anxo.Text = ""
        'txtDes_Anexo.SetFocus
        SendKeys "{TAB}"
        SendKeys "{TAB}"
    Else
        Busca_Ruc 1
        KeyAscii = 0
    End If
End If
End Sub
Sub Busca_Ruc(ByVal sOpccion As Integer)
'Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset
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
            'txtDoc_Sunat.SetFocus
            Codigo = "": Descripcion = "": TipoAdd = ""
        Else
            txtNum_Ruc.SetFocus
            'If sOpccion = 1 Then
            '    SendKeys "{TAB}"
            '    SendKeys "{TAB}"
            'Else
            '    SendKeys "{TAB}"
            'End If
        End If
    Else
        txtNum_Ruc.Text = .gexLista.Value(.gexLista.Columns("Ruc").Index)
        txtCod_TipAnex.Text = .gexLista.Value(.gexLista.Columns("Tipo").Index)
        txtCod_Anxo.Text = .gexLista.Value(.gexLista.Columns("cod_Anxo").Index)
        txtDes_Anexo.Text = .gexLista.Value(.gexLista.Columns("Descripcion").Index)
        'txtDoc_Sunat.SetFocus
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
Set Rs = Nothing
End Sub

Private Sub TxtDoc_Sunat_GotFocus()
SelectionText txtDoc_Sunat
End Sub

Private Sub TxtDoc_Sunat_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
        Flgg = ""
        Call Busca_TipoDocuSunat
End If
End Sub


Sub Busca_TipoDocuSunat()
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

Set oTipo.oParent = Me
oTipo.sQuery = "select Doc_Sunat as Codigo, cod_TipDoc as Tip_Doc, Des_TipDoc as Descripcion from cn_tiposdocum where Doc_Sunat<>'00' and Doc_Sunat LIKE '%" & Trim(txtDoc_Sunat.Text) & "%' order by Doc_Sunat"

oTipo.Caption = "Buscar Documento"
oTipo.CARGAR_DATOS

oTipo.gexLista.Columns("Codigo").Width = 900
oTipo.gexLista.Columns("Tip_Doc").Width = 900
oTipo.gexLista.Columns("Descripcion").Width = 3800

If oTipo.gexLista.RowCount > 1 Then
'    If optCtaCteSistemaAdministrativo.Value Then
        oTipo.Show vbModal
'    End If
Else
    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("tip_doc").Index)
    TipoAdd = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
End If

If Trim(Codigo) <> "" Then
    txtDoc_Sunat = Codigo 'oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
    sCod_tipdoc = Descripcion  'oTipo.gexLista.Value(oTipo.gexLista.Columns("tip_doc").Index)
    sFlg_Anticipos = DevuelveCampo("SELECT FLG_ANTICIPOS FROM CN_TIPOSDOCUM WHERE COD_TIPDOC = '" & sCod_tipdoc & "'", cCONNECT)
    sFlg_Cancela_Debe_Haber = RTrim(DevuelveCampo("SELECT ISNULL(Flg_Cancela_Debe_Haber,'') FROM CN_TIPOSDOCUM WHERE COD_TIPDOC = '" & sCod_tipdoc & "'", cCONNECT))
    
    'sFlg_Cancela_Debe_Haber = ""
    If optCtaCteSistemaAdministrativo.Value Then
        If Left(txtCuenta.Text, 2) = "42" Or Left(txtCuenta.Text, 2) = "43" Or Left(txtCuenta.Text, 2) = "46" Then
            txtCod_TipoOri = "CO"
        End If
        If Left(txtCuenta.Text, 2) = "12" Or Left(txtCuenta.Text, 2) = "13" Or Left(txtCuenta.Text, 2) = "19" Then
            txtCod_TipoOri = "VN"
        End If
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
    ElseIf Flgg = "*" Then
        ObtieneDocumContable
    Else
        txtSer_Docum.Enabled = True
        txtNum_Docum.Enabled = True
        txtCod_Moneda.Enabled = True
        txtSer_Docum.SetFocus
    End If
Else
    txtDoc_Sunat.SetFocus
End If
Unload oTipo
Set oTipo = Nothing
Set Rs = Nothing
End Sub


Private Sub txtDebesol_KeyPress(KeyAscii As Integer)
        
    If KeyAscii = vbKeyReturn Then
        If bFlg_ConversionMoneda = True Then
            txtDebeDol.Text = Round(txtDebeSol.Text / txtTipo_Cambio.Text, 2)
            txtDebeOtros.Text = Round(txtDebeDol.Text * txtTipo_Cambio_Otros.Text, 2)
        End If
        txtHaberSol.SetFocus
    Else
        If bFlg_ConversionMoneda = True Then
            txtHaberSol.Text = "0"
            txtHaberDol.Text = "0"
        End If
    End If
End Sub

Private Sub txthabersol_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
        If bFlg_ConversionMoneda = True Then
            txtHaberDol.Text = Round(txtHaberSol.Text / txtTipo_Cambio.Text, 2)
            txtHaberOtros.Text = Round(txtHaberDol.Text * txtTipo_Cambio_Otros.Text, 2)
            'txtDebeDol.SetFocus
        End If
        txtGlosa.SetFocus
    Else
        If bFlg_ConversionMoneda = True Then
            txtDebeDol.Text = "0"
            txtDebeSol.Text = "0"
            txtDebeOtros.Text = "0"
        End If
    End If
End Sub

Private Sub txtdebedol_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
        If bFlg_ConversionMoneda = True Then
            txtDebeSol.Text = Round(txtDebeDol.Text * txtTipo_Cambio.Text, 2)
            txtDebeOtros.Text = Round(txtDebeDol.Text * txtTipo_Cambio_Otros.Text, 2)
        End If
        txtHaberDol.SetFocus
    Else
        If bFlg_ConversionMoneda = True Then
            txtHaberDol.Text = "0"
            txtHaberSol.Text = "0"
            txtHaberOtros.Text = "0"
        End If
    End If
End Sub

Private Sub txtHaberDol_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
        If bFlg_ConversionMoneda = True Then
            txtHaberSol.Text = Round(txtHaberDol.Text * txtTipo_Cambio.Text, 2)
            txtHaberOtros.Text = Round(txtHaberDol.Text * txtTipo_Cambio_Otros.Text, 2)
            'SendKeys "{TAB}"
        End If
        txtGlosa.SetFocus
    Else
        If bFlg_ConversionMoneda = True Then
            txtDebeDol.Text = 0
            txtDebeSol.Text = 0
            txtDebeOtros.Text = 0
        End If
    End If
    
    
End Sub

Private Function ObtieneDocumContable() As Boolean
    Load frmShowCN_DocumCtaCte
    Set frmShowCN_DocumCtaCte.oParent = Me
    frmShowCN_DocumCtaCte.sAno = sAno
    frmShowCN_DocumCtaCte.speriodo = speriodo
    frmShowCN_DocumCtaCte.sCod_TipAnex = txtCod_TipAnex.Text
    frmShowCN_DocumCtaCte.sCod_Anxo = txtCod_Anxo.Text
    frmShowCN_DocumCtaCte.sCuenta = txtCuenta.Text
    frmShowCN_DocumCtaCte.sDoc_Sunat = txtDoc_Sunat.Text
    frmShowCN_DocumCtaCte.sSer_Docum = Trim(txtSer_Docum.Text)
    frmShowCN_DocumCtaCte.sNum_Docum = Trim(txtNum_Docum.Text)
    frmShowCN_DocumCtaCte.Buscar1
    If frmShowCN_DocumCtaCte.GridEX1.RowCount > 1 Then
        frmShowCN_DocumCtaCte.Show vbModal
        If frmShowCN_DocumCtaCte.bOk Then
            txtCod_Moneda_Asociada.Text = frmShowCN_DocumCtaCte.sCod_Moneda
            txtNom_Moneda_Asociada.Text = frmShowCN_DocumCtaCte.sNom_Moneda
                
            txtSer_Docum = frmShowCN_DocumCtaCte.sSer_Docum
            txtNum_Docum = frmShowCN_DocumCtaCte.sNum_Docum
            '----TEMPORAL --- MAXIMO SORIA ---10-09-2015
            If (RTrim(TxtCod_SubDiario) = "13" Or RTrim(TxtCod_SubDiario) = "15") And (Left(txtCuenta, 4) = "4220" Or Left(txtCuenta, 4) = "1413") Then
                Me.txtDebeSol.Text = frmShowCN_DocumCtaCte.sImp_Haber_Soles
                Me.txtHaberSol.Text = frmShowCN_DocumCtaCte.sImp_Debe_Soles
                Me.txtDebeDol.Text = frmShowCN_DocumCtaCte.sImp_Haber_Dolares
                Me.txtHaberDol.Text = frmShowCN_DocumCtaCte.sImp_Debe_Dolares
            Else
                Me.txtDebeSol.Text = frmShowCN_DocumCtaCte.sImp_Debe_Soles
                Me.txtHaberSol.Text = frmShowCN_DocumCtaCte.sImp_Haber_Soles
                Me.txtDebeDol.Text = frmShowCN_DocumCtaCte.sImp_Debe_Dolares
                Me.txtHaberDol.Text = frmShowCN_DocumCtaCte.sImp_Haber_Dolares
            End If
        End If
    ElseIf frmShowCN_DocumCtaCte.GridEX1.RowCount = 1 Then
        txtSer_Docum = frmShowCN_DocumCtaCte.GridEX1.Value(frmShowCN_DocumCtaCte.GridEX1.Columns("SER_DOCUM").Index)
        txtNum_Docum = frmShowCN_DocumCtaCte.GridEX1.Value(frmShowCN_DocumCtaCte.GridEX1.Columns("NUM_DOCUM").Index)
        txtCod_Moneda_Asociada.Text = frmShowCN_DocumCtaCte.GridEX1.Value(frmShowCN_DocumCtaCte.GridEX1.Columns("Cod_Moneda_Asociada").Index)
        txtNom_Moneda_Asociada.Text = frmShowCN_DocumCtaCte.GridEX1.Value(frmShowCN_DocumCtaCte.GridEX1.Columns("Nom_Moneda").Index)
        '----TEMPORAL --- MAXIMO SORIA ---10-09-2015
        If (RTrim(TxtCod_SubDiario) = "13" Or RTrim(TxtCod_SubDiario) = "15") And (Left(txtCuenta, 4) = "4220" Or Left(txtCuenta, 4) = "1413") Then
            txtDebeSol.Text = frmShowCN_DocumCtaCte.GridEX1.Value(frmShowCN_DocumCtaCte.GridEX1.Columns("Imp_Haber_Soles").Index)
            txtHaberSol.Text = frmShowCN_DocumCtaCte.GridEX1.Value(frmShowCN_DocumCtaCte.GridEX1.Columns("Imp_Debe_Soles").Index)
            txtDebeDol.Text = frmShowCN_DocumCtaCte.GridEX1.Value(frmShowCN_DocumCtaCte.GridEX1.Columns("Imp_Haber_Dolares").Index)
            txtHaberDol.Text = frmShowCN_DocumCtaCte.GridEX1.Value(frmShowCN_DocumCtaCte.GridEX1.Columns("Imp_Debe_Dolares").Index)
        Else
            txtDebeSol.Text = frmShowCN_DocumCtaCte.GridEX1.Value(frmShowCN_DocumCtaCte.GridEX1.Columns("Imp_Debe_Soles").Index)
            txtHaberSol.Text = frmShowCN_DocumCtaCte.GridEX1.Value(frmShowCN_DocumCtaCte.GridEX1.Columns("Imp_Haber_Soles").Index)
            txtDebeDol.Text = frmShowCN_DocumCtaCte.GridEX1.Value(frmShowCN_DocumCtaCte.GridEX1.Columns("Imp_Debe_Dolares").Index)
            txtHaberDol.Text = frmShowCN_DocumCtaCte.GridEX1.Value(frmShowCN_DocumCtaCte.GridEX1.Columns("Imp_Haber_Dolares").Index)
        End If
    End If
    Set frmShowCN_DocumCtaCte = Nothing
End Function

Private Function ObtieneDocumCtaCte() As Boolean
        Load frmShowCN_DocumCtaCte
        Set frmShowCN_DocumCtaCte.oParent = Me
        frmShowCN_DocumCtaCte.sCod_TipAnex = txtCod_TipAnex.Text
        frmShowCN_DocumCtaCte.sCod_Anxo = txtCod_Anxo.Text
        frmShowCN_DocumCtaCte.sNum_Ruc = txtNum_Ruc.Text
        frmShowCN_DocumCtaCte.sDoc_Sunat = txtDoc_Sunat.Text
        frmShowCN_DocumCtaCte.Buscar
        frmShowCN_DocumCtaCte.Show vbModal
        If frmShowCN_DocumCtaCte.bOk Then
            txtNum_Corre.Text = frmShowCN_DocumCtaCte.sNum_Corre
            dImporteTotalDocum = frmShowCN_DocumCtaCte.dImp_Total
            dImportePendienteDocum = frmShowCN_DocumCtaCte.dImp_Pendiente
            sFlg_TipMondoc = frmShowCN_DocumCtaCte.sFlg_TipMondoc
            
            txtCod_Moneda_Asociada.Text = frmShowCN_DocumCtaCte.sCod_Moneda
            txtNom_Moneda_Asociada.Text = frmShowCN_DocumCtaCte.sNom_Moneda
            
            If RTrim(sFlg_TipMondoc) = "" Then
                txtCod_Moneda.Text = "USD"
                txtNom_Moneda.Text = DevuelveCampo("SELECT NOM_MONEDA FROM TG_MONEDA WHERE COD_MONEDA = '" & txtCod_Moneda & "'", cCONNECT)
            Else
                txtCod_Moneda.Text = frmShowCN_DocumCtaCte.sCod_Moneda
                txtNom_Moneda.Text = frmShowCN_DocumCtaCte.sNom_Moneda
            End If
            
            txtSer_Docum = frmShowCN_DocumCtaCte.sSer_Docum
            txtNum_Docum = frmShowCN_DocumCtaCte.sNum_Docum
            txtDes_TipDoc = frmShowCN_DocumCtaCte.sDes_TipDoc


            If frmShowCN_DocumCtaCte.sCod_TipAnex = "C" Then
                sFlg_Cancela_Debe_Haber = "H"
            End If

            LlenaImportes
            SETCAMPO
        End If
        Set frmShowCN_DocumCtaCte = Nothing
End Function

Private Sub LlenaImportes()
            If sFlg_TipMondoc = "1" Then
                If txtDoc_Sunat.Text <> "07" And sFlg_Anticipos <> "S" Then
                    If sFlg_Cancela_Debe_Haber <> "" Then
                        If bNuevo Then
                            sFlg_DebeHaber = IIf(sFlg_Cancela_Debe_Haber = "D", "H", "D")
                        Else
                            sFlg_DebeHaber = sFlg_Cancela_Debe_Haber
                        End If
                    Else
                        sFlg_DebeHaber = "D"
                    End If
                    
                    
                    txtDebeSol.Text = IIf(sFlg_DebeHaber = "D", dImportePendienteDocum, 0)
                    txtHaberSol.Text = IIf(sFlg_DebeHaber = "D", 0, dImportePendienteDocum)
                    
                    
                    txtDebeDol.Text = IIf(sFlg_DebeHaber = "D", Round(dImportePendienteDocum / txtTipo_Cambio.Text, 2), 0)
                    txtHaberDol.Text = IIf(sFlg_DebeHaber = "D", 0, Round(dImportePendienteDocum / txtTipo_Cambio.Text, 2))
                    
                    If sFlg_DebeHaber = "D" Then
                        txtDebeSol.SetFocus
                    Else
                        txtHaberSol.SetFocus
                    End If
                Else
                    sFlg_DebeHaber = "H"
                    txtDebeSol.Text = 0
                    txtHaberSol.Text = dImportePendienteDocum
                    txtDebeDol.Text = 0
                    txtHaberDol.Text = Round(dImportePendienteDocum / txtTipo_Cambio.Text, 2)
                    txtHaberSol.SetFocus
                End If
            End If
            If sFlg_TipMondoc = "2" Then
                If txtDoc_Sunat.Text <> "07" And sFlg_Anticipos <> "S" Then
                    If sFlg_Cancela_Debe_Haber <> "" Then
                        If bNuevo Then
                            sFlg_DebeHaber = IIf(sFlg_Cancela_Debe_Haber = "D", "H", "D")
                        Else
                            sFlg_DebeHaber = sFlg_Cancela_Debe_Haber
                        End If
                    Else
                        sFlg_DebeHaber = "D"
                    End If
                    
                    txtDebeDol.Text = IIf(sFlg_DebeHaber = "D", dImportePendienteDocum, 0)
                    txtHaberDol.Text = IIf(sFlg_DebeHaber = "D", 0, dImportePendienteDocum)
                    txtDebeSol.Text = IIf(sFlg_DebeHaber = "D", Round(dImportePendienteDocum * txtTipo_Cambio.Text, 2), 0)
                    txtHaberSol.Text = IIf(sFlg_DebeHaber = "D", 0, Round(dImportePendienteDocum * txtTipo_Cambio.Text, 2))
                    
                    If sFlg_DebeHaber = "D" Then
                        txtDebeDol.SetFocus
                    Else
                        txtHaberDol.SetFocus
                    End If
                Else
                    sFlg_DebeHaber = "H"
                    txtDebeDol.Text = 0
                    txtHaberDol.Text = dImportePendienteDocum
                    txtDebeSol.Text = 0
                    txtHaberSol.Text = Round(dImportePendienteDocum * txtTipo_Cambio.Text, 2)
                    txtHaberDol.SetFocus
                End If
            End If
            
            If sFlg_TipMondoc = "" Then
                If txtDoc_Sunat.Text <> "07" And sFlg_Anticipos <> "S" Then
                    If sFlg_Cancela_Debe_Haber <> "" Then
                        If bNuevo Then
                            sFlg_DebeHaber = IIf(sFlg_Cancela_Debe_Haber = "D", "H", "D")
                        Else
                            sFlg_DebeHaber = sFlg_Cancela_Debe_Haber
                        End If
                    Else
                        sFlg_DebeHaber = "D"
                    End If
                    txtDebeOtros.Text = IIf(sFlg_DebeHaber = "D", dImportePendienteDocum, 0)
                    txtHaberOtros.Text = IIf(sFlg_DebeHaber = "D", 0, dImportePendienteDocum)
                    
                    txtDebeDol.Text = IIf(sFlg_DebeHaber = "D", Round(dImportePendienteDocum / txtTipo_Cambio_Otros.Text, 2), 0)
                    txtHaberDol.Text = IIf(sFlg_DebeHaber = "D", 0, Round(dImportePendienteDocum / txtTipo_Cambio_Otros.Text, 2))
                    txtDebeSol.Text = IIf(sFlg_DebeHaber = "D", Round(txtDebeDol.Text * txtTipo_Cambio.Text, 2), 0)
                    txtHaberSol.Text = IIf(sFlg_DebeHaber = "D", 0, Round(txtDebeDol.Text * txtTipo_Cambio.Text, 2))
                    
                    If sFlg_DebeHaber = "D" Then
                      txtDebeOtros.SetFocus
                    Else
                      txtHaberOtros.SetFocus
                    End If
                Else
                    sFlg_DebeHaber = "H"
                    txtDebeOtros.Text = 0
                    txtHaberOtros.Text = dImportePendienteDocum
                    txtDebeDol.Text = 0
                    txtHaberDol.Text = Round(dImportePendienteDocum / txtTipo_Cambio_Otros.Text, 2)
                    txtDebeSol.Text = 0
                    txtHaberSol.Text = Round(txtHaberDol.Text * txtTipo_Cambio.Text, 2)
                    
                    txtHaberDol.SetFocus
                End If
                
            End If
End Sub

Private Sub SETCAMPO()
    If sFlg_TipMondoc = "1" Then
        If txtDoc_Sunat.Text <> "07" And sFlg_Anticipos <> "S" Then
            If sFlg_Cancela_Debe_Haber <> "" Then
                If bNuevo Then
                    sFlg_DebeHaber = IIf(sFlg_Cancela_Debe_Haber = "D", "H", "D")
                Else
                    sFlg_DebeHaber = sFlg_Cancela_Debe_Haber
                End If
                
                If sFlg_DebeHaber = "D" Then
                    txtDebeSol.SetFocus
                Else
                    txtHaberSol.SetFocus
                End If
            Else
                txtDebeSol.SetFocus
            End If
        Else
            txtHaberSol.SetFocus
        End If
    End If
    If sFlg_TipMondoc = "2" Then
        If txtDoc_Sunat.Text <> "07" And sFlg_Anticipos <> "S" Then
            If sFlg_Cancela_Debe_Haber <> "" Then
                If bNuevo Then
                    sFlg_DebeHaber = IIf(sFlg_Cancela_Debe_Haber = "D", "H", "D")
                Else
                    sFlg_DebeHaber = sFlg_Cancela_Debe_Haber
                End If
                If sFlg_DebeHaber = "D" Then
                    txtDebeDol.SetFocus
                Else
                    txtHaberDol.SetFocus
                End If
            Else
                txtDebeDol.SetFocus
            End If
        Else
            txtHaberDol.SetFocus
        End If
    End If
    If sFlg_TipMondoc = "" Then
        If txtDoc_Sunat.Text <> "07" And sFlg_Anticipos <> "S" Then
            If sFlg_Cancela_Debe_Haber <> "" Then
                If bNuevo Then
                    sFlg_DebeHaber = IIf(sFlg_Cancela_Debe_Haber = "D", "H", "D")
                Else
                    sFlg_DebeHaber = sFlg_Cancela_Debe_Haber
                End If
                If sFlg_DebeHaber = "D" Then
                    txtDebeSol.SetFocus
                Else
                    txtHaberSol.SetFocus
                End If
            Else
                txtDebeOtros.SetFocus
            End If
        Else
            txtHaberOtros.SetFocus
        End If
    End If
    
End Sub

Private Sub txtSer_Docum_KeyDown(KeyCode As Integer, Shift As Integer)
    RepetirDatoAlmacenado ActiveControl, KeyCode
End Sub

Private Sub txtSer_Docum_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
''''''''''''        If IsNumeric(txtSer_Docum.Text) And RTrim(txtSer_Docum.Text) <> "" Then
''''''''''''            txtSer_Docum = StrZero(txtSer_Docum.Text, 3)
''''''''''''        End If
        
        txtNum_Docum.SetFocus
    End If
End Sub


Private Sub txtTipo_Cambio_GotFocus()
    SelectionText txtTipo_Cambio
End Sub

Private Sub Grabar()
On Error GoTo errx
Dim sSQL As String
Dim sFlg_DebeHaber As String
Dim dImporte_Soles As Double
Dim dImporte_dolares As Double
Dim dImporte_Otros As Double

If txtHaberDol.Text < 0 Or txtHaberSol.Text < 0 Or txtDebeDol < 0 Or txtDebeSol < 0 Then
    Aviso "No se permite el ingreso de Importes Negativos", 1
    Exit Sub
End If

If txtDebeSol.Text <> "0" Then
    sFlg_DebeHaber = "D"
    dImporte_Soles = txtDebeSol
    dImporte_dolares = txtDebeDol
    dImporte_Otros = txtDebeOtros
    
    If txtDebeSol.Text > 0 And txtDebeDol.Text = 0 And TxtAno.Text >= "2006" Then
        Aviso "Verifique podría requerir Importe en Dólares ", 1
        'Exit Sub
    End If
    
    If txtDebeDol.Text > 0 And txtDebeSol.Text = 0 And TxtAno.Text >= "2006" Then
        Aviso "Verifique podría requerir Importe en Soles", 1
        'Exit Sub
    End If
    
Else
    sFlg_DebeHaber = "H"
    dImporte_Soles = txtHaberSol
    dImporte_dolares = txtHaberDol
    dImporte_Otros = txtHaberOtros
    
    If txtHaberSol.Text > 0 And txtHaberDol.Text = 0 And TxtAno.Text >= "2006" Then
        Aviso "Verifique podría requerir Importe en Dólares ", 1
        'Exit Sub
    End If
    
    If txtHaberDol.Text > 0 And txtHaberSol.Text = 0 And TxtAno.Text >= "2006" Then
        Aviso "Verifique podría requerir Importe en Soles", 1
        'Exit Sub
    End If
    
End If
                
If sACCION <> "D" Then ''''And ComputerName() <> "JCACERES" Then
    If Val(txtHaberDol.Text) + Val(txtHaberSol.Text) + Val(txtDebeDol.Text) + Val(txtDebeSol.Text) = 0 Then
        Aviso "Es obligatorio ingresar Importes en Soles /Dólares", 1
        Exit Sub
    End If
End If

sSQL = "CN_MOVIMIENTO_Detalle_MAN '$', $ , '$','$','$',$ ,$,'$','$','$','$','$','$','$'," & _
    " '$',$,$,$,'$',$,'$','$','$','$','$','$','$','$','$',$, '$','C','S','S', 0 "

sSQL = VBsprintf(sSQL, sACCION, dNum_Transaccion, sCod_TipoDiario, sAno, speriodo, _
    dNum_Registro, Val(txtSEcuencia.Text), txtCuenta.Text, sCod_tipdoc, txtSer_Docum, txtNum_Docum, _
    txtNum_Ruc, txtCod_TipAnex, txtCod_Anxo, sFlg_DebeHaber, dImporte_Soles, dImporte_dolares, dImporte_Otros, txtCod_Moneda, _
    txtTipo_Cambio, txtCod_TipoOri, txtNum_Corre, txtSec_Corre, vusu, ComputerName(), txtGlosa, _
    txtCod_CenCosto, txtFec_VenDoc.Text, txtAnalisisAdicional.Text, txtTipo_Cambio_Otros.Text, txtCod_Moneda.Text)

ExecuteCommandSQL cCONNECT, sSQL

GuardarDatosTrabajo

oParent.Buscar
oParent.oParent.Buscar
Unload Me

Exit Sub
errx:
    errores err.Number
End Sub

Private Sub cmdNuevoDocum_Click()
    bNuevo = False
    Load FrmAddDocum
    FrmAddDocum.sACCION = "I"
    FrmAddDocum.bEsOtroDocumento = True
    FrmAddDocum.txtCod_TipAne.Text = "P"
    FrmAddDocum.inpFec_EmiDoc.Text = sFec_Comprob
    FrmAddDocum.InpFec_RegDoc.Text = sFec_Comprob
    FrmAddDocum.txtNum_Ruc.Text = txtNum_Ruc.Text
    FrmAddDocum.Show vbModal
    If FrmAddDocum.vOk Then
        sCod_tipdoc = FrmAddDocum.sCod_tipdoc
        txtDoc_Sunat = DevuelveCampo("SELECT DOC_SUNAT FROM CN_TIPOSDOCUM WHERE COD_TIPDOC = '" & sCod_tipdoc & "'", cCONNECT)
        txtNum_Corre.Text = FrmAddDocum.sNum_Corre
        dImporteTotalDocum = FrmAddDocum.dImp_Total
        dImportePendienteDocum = FrmAddDocum.dImp_Pendiente
        txtCod_Moneda_Asociada = FrmAddDocum.sCod_Moneda
        txtNom_Moneda_Asociada = FrmAddDocum.sNom_Moneda
        If UCase(FrmAddDocum.sCod_Moneda) <> "SOL" And UCase(FrmAddDocum.sCod_Moneda) <> "USD" Then
            txtCod_Moneda.Text = "USD"
        Else
            txtCod_Moneda.Text = FrmAddDocum.sCod_Moneda
            txtNom_Moneda.Text = FrmAddDocum.sNom_Moneda
        End If
        sFlg_TipMondoc = FrmAddDocum.sFlg_TipMondoc
        txtSer_Docum = FrmAddDocum.sSer_Docum
        txtNum_Docum = FrmAddDocum.sNum_Docum
        txtDes_TipDoc = FrmAddDocum.sDes_TipDoc
        txtCod_TipoOri = "CO"
        txtDes_TipoOri = DevuelveCampo("SELECT DES_TIPOORI FROM Cn_Tipo_Origen WHERE COD_TIPOORI = '" & txtCod_TipoOri.Text & "'", cCONNECT)
        sFlg_Anticipos = DevuelveCampo("SELECT FLG_ANTICIPOS FROM CN_TIPOSDOCUM WHERE COD_TIPDOC = '" & sCod_tipdoc & "'", cCONNECT)
        sFlg_Cancela_Debe_Haber = RTrim(DevuelveCampo("SELECT ISNULL(Flg_Cancela_Debe_Haber,'') FROM CN_TIPOSDOCUM WHERE COD_TIPDOC = '" & sCod_tipdoc & "'", cCONNECT))
        bNuevo = True
        LlenaImportes
    End If
    Set FrmAddDocum = Nothing
    SETCAMPO
    
End Sub

Private Sub txtTipo_Cambio_KeyDown(KeyCode As Integer, Shift As Integer)
    RepetirDatoAlmacenado ActiveControl, KeyCode
End Sub

Private Sub txtTipo_Cambio_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
        RecalculaImportes
        'SendKeys "{TAB}"
    End If
End Sub

Private Sub txtTipo_Cambio_Otros_KeyDown(KeyCode As Integer, Shift As Integer)
    RepetirDatoAlmacenado ActiveControl, KeyCode
End Sub

Private Sub txtTipo_Cambio_Otros_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
        
        RecalculaImportes
        If sFlg_TipMondoc = "1" Then
            txtDebeSol.SetFocus
        End If
        If sFlg_TipMondoc = "2" Then
            txtDebeDol.SetFocus
        End If
        If sFlg_TipMondoc = "" Then
            txtDebeOtros.SetFocus
        End If
    End If
End Sub

Private Sub GuardarDatosTrabajo()
varTrabajotxtCuenta = txtCuenta
varTrabajotxtNum_Ruc = txtNum_Ruc
varTrabajotxtCod_TipAnex = txtCod_TipAnex
varTrabajotxtCod_Anxo = txtCod_Anxo
varTrabajotxtDoc_Sunat = txtDoc_Sunat
varTrabajotxtDes_TipDoc = txtDes_TipDoc
varTrabajotxtSer_Docum = txtSer_Docum
varTrabajotxtNum_Docum = txtNum_Docum
varTrabajotxtNum_Corre = txtNum_Corre
varTrabajotxtCod_Moneda = txtCod_Moneda
varTrabajotxtNom_Moneda = txtNom_Moneda
varTrabajotxtTipo_Cambio = txtTipo_Cambio
varTrabajotxtTipo_Cambio_Otros = txtTipo_Cambio_Otros
varTrabajotxtGlosa = txtGlosa
varTrabajotxtAnalisisAdicional = txtAnalisisAdicional
varTrabajotxtDebeSol = txtDebeSol
varTrabajotxtHaberSol = txtHaberSol
varTrabajotxtDebeDol = txtDebeDol
varTrabajotxtHaberDol = txtHaberDol
varTrabajotxtDebeOtros = txtDebeOtros
varTrabajotxtHaberOtros = txtHaberOtros
End Sub



Public Function RepetirDatoAlmacenado(ByVal texto As Object, KeyCode As Integer) As Boolean
    If KeyCode = vbKeyF9 And Me.Visible And texto.Enabled Then
        Select Case UCase(texto.Name)
            Case UCase("txtCuenta")
                texto = varTrabajotxtCuenta
                SendKeys "{ENTER}"
            Case UCase("txtNum_Ruc")
                texto = varTrabajotxtNum_Ruc
                SendKeys "{ENTER}"
            Case UCase("txtCod_TipAnex")
                texto = varTrabajotxtCod_TipAnex
            Case UCase("txtCod_Anxo")
                texto = varTrabajotxtCod_Anxo
                SendKeys "{ENTER}"
            Case UCase("txtDoc_Sunat")
                texto = varTrabajotxtDoc_Sunat
                SendKeys "{ENTER}"
            Case UCase("txtDes_TipDoc")
                texto = varTrabajotxtDes_TipDoc
            Case UCase("txtSer_Docum")
                texto = varTrabajotxtSer_Docum
                SendKeys "{ENTER}"
            Case UCase("txtNum_Docum")
                texto = varTrabajotxtNum_Docum
                SendKeys "{ENTER}"
            Case UCase("txtNum_Corre")
                texto = varTrabajotxtNum_Corre
            Case UCase("txtCod_Moneda")
                texto = varTrabajotxtCod_Moneda
                SendKeys "{ENTER}"
            Case UCase("txtNom_Moneda")
                texto = varTrabajotxtNom_Moneda
                SendKeys "{ENTER}"
            Case UCase("txtTipo_Cambio")
                texto = varTrabajotxtTipo_Cambio
                SendKeys "{ENTER}"
            Case UCase("txtTipo_Cambio_Otros")
                texto = varTrabajotxtTipo_Cambio_Otros
                SendKeys "{ENTER}"
            Case UCase("txtGlosa")
                texto = varTrabajotxtGlosa
                SendKeys "{ENTER}"
            Case UCase("txtAnalisisAdicional")
                texto = varTrabajotxtAnalisisAdicional
                SendKeys "{ENTER}"
            Case UCase("txtDebeSol")
                texto = varTrabajotxtDebeSol
            Case UCase("txtHaberSol")
                texto = varTrabajotxtHaberSol
            Case UCase("txtDebeDol")
                texto = varTrabajotxtDebeDol
            Case UCase("txtHaberDol")
                texto = varTrabajotxtHaberDol
            Case UCase("txtDebeOtros")
                texto = varTrabajotxtDebeOtros
            Case UCase("txtHaberOtros")
                texto = varTrabajotxtHaberOtros
        End Select
        
    End If
End Function



Private Sub RecalculaImportes()

    If sFlg_TipMondoc = "1" Then
        If txtDebeSol.Text > 0 Then
            txtDebesol_KeyPress vbKeyReturn
        End If
        If txtHaberSol.Text > 0 Then
            txthabersol_KeyPress vbKeyReturn
        End If
    End If
    
    If sFlg_TipMondoc = "2" Then
        If txtDebeDol.Text > 0 Then
            txtdebedol_KeyPress vbKeyReturn
        End If
        If txtHaberDol.Text > 0 Then
            txtHaberDol_KeyPress vbKeyReturn
        End If
        
    End If
    
    If sFlg_TipMondoc = "" Then
        If txtDebeOtros.Text > 0 Then
            txtDebeOtros_KeyPress vbKeyReturn
        End If
        If txtHaberOtros.Text > 0 Then
            txtHaberOtros_KeyPress vbKeyReturn
        End If
    End If
End Sub


Private Sub txtCod_Moneda_Asociada_KeyDown(KeyCode As Integer, Shift As Integer)
RepetirDatoAlmacenado ActiveControl, KeyCode
End Sub

Private Sub TxtCod_Moneda_Asociada_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
        If Trim(txtCod_Moneda_Asociada.Text) = "" Then
             Call MUESTRA_MONEDAS3(3)
        Else
            Call MUESTRA_MONEDAS3(1)
        End If
    End If
End Sub

Sub MUESTRA_MONEDAS3(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                strSQL = "SELECT NOM_MONEDA from TG_MONEDA where COD_MONEDA = '" & txtCod_Moneda_Asociada.Text & "' "
                txtNom_Moneda_Asociada.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                strSQL = "SELECT FLG_TIPMONDOC from TG_MONEDA where COD_MONEDA = '" & txtCod_Moneda_Asociada.Text & "' "
                sFlg_TipMondoc = Trim(DevuelveCampo(strSQL, cCONNECT))
                
                'dtpFec_RegDoc.SetFocus
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción , Flg_TipMondoc as TipoAdd FROM TG_MONEDA  WHERE NOM_MONEDA LIKE '" & Trim(txtNom_Moneda_Asociada.Text) & "%'"
                Else
                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción , Flg_TipMondoc as TipoAdd FROM TG_MONEDA ORDER BY 1 "
                End If
                
                oTipo.CARGAR_DATOS
                oTipo.Show 1
                If Codigo <> "" Then
                    txtCod_Moneda_Asociada.Text = Trim(Codigo)
                    txtNom_Moneda_Asociada.Text = Trim(Descripcion)
                    sFlg_TipMondoc = Trim(TipoAdd)
                    'dtpFec_RegDoc.SetFocus
                    txtCod_Moneda.SetFocus
                End If
                Codigo = "": Descripcion = ""
                Set oTipo = Nothing
                Set Rs = Nothing
    End Select

End Sub

Public Sub Muestra_CentroCostos(opcion As Integer)
Dim iRows As Long
Dim rstAux As ADODB.Recordset
Dim strSQL As String

    Me.txtCod_CenCosto = Trim(Me.txtCod_CenCosto)
    Me.txtDes_CenCosto = Trim(Me.txtDes_CenCosto)
    
    strSQL = "exec SP_MUESTRA_TG_CENCOSTO '" & opcion & "', '" & Trim(Me.txtCod_CenCosto.Text) & "', '" & Trim(Me.txtDes_CenCosto.Text) & "','D'"
    
'    strSQL = " SELECT RTRIM(Cod_CenCost) as 'Codigo' , RTRIM(Des_CenCost) AS 'Descripción' FROM Tg_CenCosto WHERE flg_estado='A' and "
'    Select Case opcion
'    Case 1: strSQL = strSQL & " Cod_CenCosto  like '%" & Trim(Me.txtCod_CenCosto.Text) & "%' "
'    Case 2: strSQL = strSQL & " Des_CenCost  like '%" & Trim(Me.txtDes_CenCosto.Text) & "%' "
'    Case 3: strSQL = " SELECT RTRIM(Cod_CenCost) as 'Codigo' , RTRIM(Des_CenCost) AS 'Descripción' FROM Tg_CenCosto WHERE flg_estado='A'"
'    End Select
    
    Me.txtCod_CenCosto = ""
    Me.txtDes_CenCosto = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .CARGAR_DATOS
        
        Codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            Codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCIóN").Index)
        End If
        
        If Codigo <> "" Then
            txtCod_CenCosto = RTrim(Codigo)
            txtDes_CenCosto = RTrim(Descripcion)
            SendKeys "{TAB}"
            SendKeys "{TAB}"
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub
