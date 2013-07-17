VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmGenerarCtaCteHistorica 
   Caption         =   "Generar Cuenta Corriente Contable"
   ClientHeight    =   2145
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   2145
   ScaleWidth      =   4680
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Argumentos de Búsqueda"
      Height          =   2040
      Left            =   45
      TabIndex        =   0
      Top             =   15
      Width           =   4560
      Begin VB.TextBox txtCod_TipoOri 
         Height          =   300
         Left            =   1275
         TabIndex        =   6
         Top             =   675
         Width           =   375
      End
      Begin VB.TextBox txtDes_TipoOri 
         Height          =   300
         Left            =   1695
         TabIndex        =   5
         Top             =   675
         Width           =   1530
      End
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1290
         MaxLength       =   4
         TabIndex        =   2
         Top             =   270
         Width           =   540
      End
      Begin VB.TextBox txtPeriodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1905
         MaxLength       =   2
         TabIndex        =   1
         Top             =   270
         Width           =   360
      End
      Begin FunctionsButtons.FunctButt acbOkCancel 
         Height          =   525
         Left            =   1185
         TabIndex        =   3
         Top             =   1260
         Width           =   2325
         _ExtentX        =   4101
         _ExtentY        =   926
         Custom          =   $"frmGenerarCtaCteHistorica.frx":0000
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1100
         ControlHeigth   =   500
         ControlSeparator=   80
      End
      Begin VB.Label Label21 
         Caption         =   "Tipo Origen"
         Height          =   450
         Left            =   150
         TabIndex        =   7
         Top             =   630
         Width           =   495
      End
      Begin VB.Label Label1 
         Caption         =   "Año / Período:"
         Height          =   210
         Left            =   180
         TabIndex        =   4
         Tag             =   "Document Type"
         Top             =   300
         Width           =   1230
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   1545
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmGenerarCtaCteHistorica"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String

Sub MUESTRA_TIPO_ORIGEN(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                strSQL = "SELECT DES_TIPOORI from CN_TIPO_ORIGEN where COD_TIPOORI = '" & txtCod_TipoOri.Text & "'"
                txtDes_TipoOri.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                acbOkCancel.SetFocus
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT COD_TIPOORI as Código, DES_TIPOORI as Descripción FROM CN_TIPO_ORIGEN WHERE COD_TIPOORI LIKE '" & Trim(txtDes_TipoOri.Text) & "%'"
                Else
                    oTipo.sQuery = "SELECT COD_TIPOORI as Código, DES_TIPOORI as Descripción FROM CN_TIPO_ORIGEN "
                End If
                
                oTipo.CARGAR_DATOS
                oTipo.Show 1
                If Codigo <> "" Then
                    txtCod_TipoOri.Text = Trim(Codigo)
                    txtDes_TipoOri.Text = Trim(Descripcion)
                    acbOkCancel.SetFocus
                End If
                Codigo = "": Descripcion = ""
                Set oTipo = Nothing
                Set Rs = Nothing
    End Select
End Sub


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

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtPeriodo.SetFocus
    End If
End Sub

Private Sub txtCod_TipoOri_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Trim(txtCod_TipoOri.Text) = "" Then
             Call MUESTRA_TIPO_ORIGEN(3)
        Else
            Call MUESTRA_TIPO_ORIGEN(1)
        End If
    End If
End Sub


Private Sub txtPeriodo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtCod_TipoOri.SetFocus
    End If

End Sub

Private Sub Procesar()
On Error GoTo errx
Dim sSQL As String

sSQL = "CN_Genera_CtaCteHistorica '$','$','$','$','$'"
sSQL = VBsprintf(sSQL, txtAno.Text, txtPeriodo.Text, txtCod_TipoOri.Text, vusu, ComputerName())

ExecuteCommandSQL cCONNECT, sSQL
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO

Unload Me

Exit Sub
errx:
    errores err.Number
End Sub

