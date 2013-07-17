VERSION 5.00
Begin VB.Form FrmCargaInfoLibro 
   BackColor       =   &H00C0C0C0&
   Caption         =   "Carga Información a  Libro"
   ClientHeight    =   2745
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4560
   LinkTopic       =   "Form1"
   ScaleHeight     =   2745
   ScaleWidth      =   4560
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   2310
      TabIndex        =   5
      Top             =   1950
      Width           =   1320
   End
   Begin VB.CommandButton CmdAceptar 
      Caption         =   "Aceptar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   645
      Left            =   585
      TabIndex        =   4
      Top             =   1935
      Width           =   1425
   End
   Begin VB.ComboBox CboMes 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   1395
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1140
      Width           =   2580
   End
   Begin VB.ComboBox CboAno 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   405
      Width           =   1140
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Mes :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   630
      TabIndex        =   1
      Top             =   1155
      Width           =   480
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Año :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   630
      TabIndex        =   0
      Top             =   525
      Width           =   450
   End
End
Attribute VB_Name = "FrmCargaInfoLibro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdAceptar_Click()
Dim eCuentaContable As String
Dim ANO As String
Dim Mes As String

Dim cod_moneda As String
Dim MaximoNivelCuenta As String
Dim Cuenta As String
Dim COD_USUARIO As String

ANO = CboAno.Text
Mes = Format(CboMes.ListIndex + 1, "00")
MaximoNivelCuenta = 8
Cuenta = "10"
eCuentaContable = DevuelveCampo("SELECT CuentaContable From Cn_PLE_031700 WHERE Ano = '" & ANO & "' And Mes='" & Mes & "'", cCONNECT)

If Trim(eCuentaContable) <> "" Then
    If MsgBox("Ya Existe Información Para Periodo que desea Cargar" & vbLf & " Año :" & ANO & vbLf & "Mes :" & Mes & vbLf & "¿Desea Cargar de Todas Maneras ?", vbQuestion + vbYesNo, "Carga") = vbYes Then
    
            Call CargarDatos2("ProcCN_REP_SUNAT_F3_17_ANX1_BCE_COMP_Cargar", ANO, Mes, cod_moneda, CDbl(MaximoNivelCuenta), Cuenta, COD_USUARIO, Frm031700BalanceComprobacion.DatosDetalle)
            Unload Me
    End If
Else
    If MsgBox("¿Esta Seguro  de Cargar la Información Para el " & vbLf & "Año : " & ANO & vbLf & "Mes : " & Mes & " ?", vbQuestion + vbYesNo, "Carga") = vbYes Then
    
            Call CargarDatos2("ProcCN_REP_SUNAT_F3_17_ANX1_BCE_COMP_Cargar", ANO, Mes, cod_moneda, CDbl(MaximoNivelCuenta), Cuenta, vusu, Frm031700BalanceComprobacion.DatosDetalle)
            Unload Me
    End If
End If


End Sub

Private Sub CmdCancelar_Click()
Unload Me
End Sub

Private Sub Form_Load()
Call Anno(CboAno)
Call Mes_Anno(CboMes)
End Sub
