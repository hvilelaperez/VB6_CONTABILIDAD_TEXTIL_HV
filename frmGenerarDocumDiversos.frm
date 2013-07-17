VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmGenerarDocumDiversos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Generar Cta Cte Documentos Diversos"
   ClientHeight    =   1875
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3885
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1875
   ScaleWidth      =   3885
   StartUpPosition =   1  'CenterOwner
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   660
      TabIndex        =   5
      Top             =   1110
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmGenerarDocumDiversos.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   1815
      Left            =   0
      TabIndex        =   0
      Top             =   30
      Width           =   3855
      Begin VB.TextBox txtPeriodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1320
         MaxLength       =   2
         TabIndex        =   2
         Top             =   570
         Width           =   1590
      End
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1320
         MaxLength       =   4
         TabIndex        =   1
         Top             =   240
         Width           =   1560
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Período:"
         Height          =   195
         Left            =   90
         TabIndex        =   4
         Tag             =   "Document Type"
         Top             =   600
         Width           =   615
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Año :"
         Height          =   195
         Left            =   210
         TabIndex        =   3
         Tag             =   "Document Type"
         Top             =   270
         Width           =   375
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   3450
      Top             =   750
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmGenerarDocumDiversos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim sSQL As String
On Error GoTo errx
Select Case ActionName
 Case "ACEPTAR"
    sSQL = "CN_Procesa_Saldos_Docum_Diversos '$','$'"
    sSQL = VBsprintf(sSQL, txtAno.Text, txtPeriodo)
    ExecuteCommandSQL cCONNECT, sSQL
    Aviso "Proceso culmino satisfactoriamente", vbInformation
    Unload Me
 Case "CANCELAR"
    Unload Me
End Select
Exit Sub
errx:
    errores err.Number
End Sub

Private Sub TxtAno_GotFocus()
SelectionText txtAno
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub txtPeriodo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        FunctButt1.SetFocus
    End If
End Sub

Private Sub TxtPeriodo_Gotfocus()
    SelectionText txtPeriodo
End Sub

Private Sub Form_Load()
    txtAno = sAnoContableVigente
    txtPeriodo = sPeriodoContableVigente
    txtDes_TipoOri = DevuelveCampo("SELECT Des_TipoOri from CN_Tipo_Origen WHERE Cod_TipoOri = '" & txtCod_TipoOri & "'", cCONNECT)
    
    'FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
    
End Sub

