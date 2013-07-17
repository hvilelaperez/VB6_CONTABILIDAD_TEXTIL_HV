VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmAcumuladordeSaldos 
   Caption         =   "Acumulador de Saldos"
   ClientHeight    =   1740
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3210
   LinkTopic       =   "Form1"
   ScaleHeight     =   1740
   ScaleWidth      =   3210
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Argumentos de Búsqueda"
      Height          =   1590
      Left            =   120
      TabIndex        =   0
      Top             =   60
      Width           =   2940
      Begin VB.TextBox txtPeriodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1920
         MaxLength       =   2
         TabIndex        =   2
         Top             =   240
         Width           =   360
      End
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1305
         MaxLength       =   4
         TabIndex        =   1
         Top             =   240
         Width           =   540
      End
      Begin FunctionsButtons.FunctButt acbOkCancel 
         Height          =   525
         Left            =   330
         TabIndex        =   4
         Top             =   735
         Width           =   2325
         _ExtentX        =   4101
         _ExtentY        =   926
         Custom          =   "7~0~PROCESAR~True~True~&Procesar~0~0~4~~0~True~False~&Procesar~~1~0~CANCELAR~True~True~Cancelar~0~0~3~~0~False~True~Cancelar~"
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1100
         ControlHeigth   =   500
         ControlSeparator=   80
      End
      Begin VB.Label Label1 
         Caption         =   "Año / Período:"
         Height          =   210
         Left            =   120
         TabIndex        =   3
         Tag             =   "Document Type"
         Top             =   270
         Width           =   1230
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   30
      Top             =   1305
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmAcumuladordeSaldos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub acbOkCancel_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "PROCESAR"
            Procesar
        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Private Sub Form_Load()
    txtAno = sAnoContableVigente
    txtPeriodo = sPeriodoContableVigente

End Sub

Private Sub Procesar()
On Error GoTo errx
Dim sSql As String

sSql = "CN_Recalcula_Saldos_Contables '$' , '$'"
sSql = VBsprintf(sSql, txtAno.Text, txtPeriodo.Text)

ExecuteCommandSQL cCONNECT, sSql
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Unload Me
Exit Sub
errx:
    errores err.Number

End Sub
