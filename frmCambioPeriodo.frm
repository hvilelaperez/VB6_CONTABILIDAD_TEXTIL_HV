VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmCambioPeriodo 
   Caption         =   "Cambio de Período Vigente"
   ClientHeight    =   1575
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4245
   LinkTopic       =   "Form1"
   ScaleHeight     =   1575
   ScaleWidth      =   4245
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtPeriodo 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   2025
      MaxLength       =   2
      TabIndex        =   1
      Top             =   210
      Width           =   360
   End
   Begin VB.TextBox txtAno 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   1410
      MaxLength       =   4
      TabIndex        =   0
      Top             =   210
      Width           =   540
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   255
      TabIndex        =   3
      Top             =   810
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"frmCambioPeriodo.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   2115
      Top             =   1200
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label1 
      Caption         =   "Año / Período:"
      Height          =   210
      Left            =   330
      TabIndex        =   2
      Tag             =   "Document Type"
      Top             =   240
      Width           =   1230
   End
End
Attribute VB_Name = "frmCambioPeriodo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    txtAno = sAnoContableVigente
    txtPeriodo = sPeriodoContableVigente
    
    Me.FunctButt2.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
    
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            CambiarPeriodoVigente True
        Case "FIJARVIGENTE"
            FijarPeriodoVigente
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub CambiarPeriodoVigente(bUnload As Boolean)
    If Val(txtAno.Text) <= 0 Then
        Aviso "ANO CONTABLE INCORRECTO. VERIFICAR", 2
        Exit Sub
    End If
    If Val(txtPeriodo.Text) < 0 Then
        Aviso "PERIODO CONTABLE INCORRECTO. VERIFICAR", 2
        Exit Sub
    End If
    
    If Val(txtPeriodo.Text) > 13 Then
        Aviso "PERIODO CONTABLE NO PUEDE SER MAYOR AL CIERRE. VERIFICAR", 2
        Exit Sub
    End If
    
    sAnoContableVigente = txtAno
    sPeriodoContableVigente = StrZero(txtPeriodo, 2)
    sAnoPeriodoContableVigente = sAnoContableVigente + sPeriodoContableVigente
    oMDIParent.Tag = sAnoPeriodoContableVigente

    If bUnload Then
        Unload Me
    End If
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtPeriodo.SetFocus
    End If
End Sub

Private Sub txtPeriodo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        FunctButt2.SetFocus
    End If
End Sub


Private Sub FijarPeriodoVigente()
On Error GoTo errx
Dim sSql As String

CambiarPeriodoVigente False

sSql = "CN_MARCAR_PERIODO_TRABAJO_VIGENTE '$','$'"

sSql = VBsprintf(sSql, txtAno.Text, txtPeriodo)
ExecuteCommandSQL cCONNECT, sSql

Unload Me

Exit Sub
errx:
    errores err.Number
End Sub


