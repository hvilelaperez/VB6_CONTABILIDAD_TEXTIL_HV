VERSION 5.00
Begin VB.Form FrmCargaInfoLibro2 
   BackColor       =   &H00C0C0C0&
   Caption         =   "Cargar Información a Libro"
   ClientHeight    =   3030
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4560
   LinkTopic       =   "Form1"
   ScaleHeight     =   3030
   ScaleWidth      =   4560
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Rango"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1155
      Left            =   165
      TabIndex        =   4
      Top             =   900
      Width           =   4245
      Begin VB.ComboBox CboMesF 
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
         Left            =   1410
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   690
         Width           =   2580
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
         Left            =   1425
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   225
         Width           =   2580
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mes Final :"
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
         Left            =   375
         TabIndex        =   8
         Top             =   735
         Width           =   960
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mes Inicial :"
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
         Left            =   360
         TabIndex        =   6
         Top             =   300
         Width           =   1035
      End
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
      Left            =   1200
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   345
      Width           =   1140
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
      Left            =   405
      TabIndex        =   1
      Top             =   2250
      Width           =   1425
   End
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
      Left            =   2130
      TabIndex        =   0
      Top             =   2265
      Width           =   1320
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
      Left            =   450
      TabIndex        =   3
      Top             =   465
      Width           =   450
   End
End
Attribute VB_Name = "FrmCargaInfoLibro2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdAceptar_Click()
Dim eCuentaContable As String
Dim ANO As String
Dim MES As String
Dim MESF As String


ANO = CboAno.Text
MES = Format(CboMes.ListIndex + 1, "00")
MESF = Format(CboMesF.ListIndex + 1, "00")


            'eCuentaContable = DevuelveCampo("SELECT Cod_CtaCont From CN_PLE_030200 WHERE Ano = '" & ANO & "' And Mes='" & MES & "'", cCONNECT)
            eCuentaContable = DevuelveCampo(Consulta & "'" & ANO & "' And MES = '" & MES & "'", cCONNECT)
            If Trim(eCuentaContable) <> "" Then
                If MsgBox("Ya Existe Información Para Periodo que desea Cargar" & vbLf & " Año :" & ANO & vbLf & "Mes :" & MES & vbLf & "¿Desea Cargar de Todas Maneras ?", vbQuestion + vbYesNo, "Carga") = vbYes Then
                        'Call CargarDatos3("procCN_PLE_032000_Cargar", ANO, MES, MESF, Frm030200SaldoCuenta10.DatosDetalle)
                        Call CargarDatos3(eProcedimiento, ANO, MES, MESF, Formulario.DatosDetalle)
                        Unload Me
                End If
            Else
                If MsgBox("¿Esta Seguro  de Cargar la Información Para el " & vbLf & "Año : " & ANO & vbLf & "Mes : " & MES & " ?", vbQuestion + vbYesNo, "Carga") = vbYes Then
                        'Call CargarDatos3("procCN_PLE_032000_Cargar", ANO, MES, MESF, Frm030200SaldoCuenta10.DatosDetalle)
                        Call CargarDatos3(eProcedimiento, ANO, MES, MESF, Formulario.DatosDetalle)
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
Call Mes_Anno(CboMesF)
End Sub
