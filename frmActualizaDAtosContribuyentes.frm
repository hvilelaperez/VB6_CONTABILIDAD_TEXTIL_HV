VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmActualizaDAtosContribuyentes 
   Caption         =   "Actualizar Información Contribuyentes"
   ClientHeight    =   1230
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8370
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1230
   ScaleWidth      =   8370
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Datos"
      Height          =   1140
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   8310
      Begin VB.CommandButton cmdActualizar 
         Caption         =   "Actualizar Información"
         Height          =   435
         Left            =   5400
         TabIndex        =   3
         Top             =   240
         Width           =   2760
      End
      Begin VB.TextBox txtRuta 
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   285
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   1
         Text            =   "\\192.168.1.9\CargaMasivaSunat\..."
         Top             =   330
         Width           =   4020
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         Caption         =   "Archivos : AgenRet_TXT.txt / BueCont_TXT.txt / AgenPerc_TXT.txt / AgenPercVI_TXT "
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   4
         Tag             =   "Document Type"
         Top             =   780
         Width           =   6345
      End
      Begin VB.Label Label1 
         Caption         =   "Ubicación :"
         Height          =   210
         Left            =   120
         TabIndex        =   2
         Tag             =   "Document Type"
         Top             =   330
         Width           =   1890
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   3480
      Top             =   3360
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmActualizaDAtosContribuyentes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub cmdActualizar_Click()
On Error GoTo errx
Dim ssql As String, cCONNECTsa As String, Ruta As String

If vemp = "01" Or vemp = "63" Then
    cCONNECTsa = "Provider=SQLOLEDB.1;Persist Security Info=False;User ID=sa;pwd=1234567890;Initial Catalog=ONLY_STAR;Data Source=SERVERDATA"
ElseIf vemp = "07" Then
    cCONNECTsa = "Provider=SQLOLEDB.1;Persist Security Info=False;User ID=sa;pwd=1234567890;Initial Catalog=PRECOTEX_TEXTIL;Data Source=SERVERDATA"
ElseIf vemp = "54" Then
    cCONNECTsa = "Provider=SQLOLEDB.1;Persist Security Info=False;User ID=sa;pwd=1234567890;Initial Catalog=SMART;Data Source=SERVERDATA"
ElseIf vemp = "56" Then
    cCONNECTsa = "Provider=SQLOLEDB.1;Persist Security Info=False;User ID=sa;pwd=1234567890;Initial Catalog=VYD;Data Source=SERVERDATA"
Else
    cCONNECTsa = ""
End If

Ruta = Left(txtRuta.Text, Len(txtRuta.Text) - 3)
ssql = "CN_Acualiza_InfoContribuyentes '" & Ruta & "'"
ExecuteSQL cCONNECTsa, ssql
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Unload Me
cCONNECTsa = ""
Exit Sub
errx:
    errores err.Number
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

End Sub

Private Sub Form_Load()

End Sub
