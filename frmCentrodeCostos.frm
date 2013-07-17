VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmCentrodeCostos 
   Caption         =   "Centro de Costos"
   ClientHeight    =   2070
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9540
   LinkTopic       =   "Form1"
   ScaleHeight     =   2070
   ScaleWidth      =   9540
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtDes_Cuenta 
      Height          =   315
      Left            =   2610
      TabIndex        =   6
      Top             =   480
      Width           =   6735
   End
   Begin VB.TextBox txtCod_Cuenta 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1095
      MaxLength       =   14
      TabIndex        =   0
      Top             =   480
      Width           =   1455
   End
   Begin VB.TextBox TxtTipo_Orden 
      Height          =   300
      Left            =   1095
      TabIndex        =   1
      Text            =   "D"
      Top             =   900
      Width           =   540
   End
   Begin VB.TextBox TxtDes_Orden 
      Height          =   300
      Left            =   2610
      TabIndex        =   5
      Top             =   900
      Width           =   6735
   End
   Begin VB.CommandButton CmdTipOrden 
      Caption         =   "..."
      Height          =   300
      Left            =   2130
      TabIndex        =   4
      Top             =   900
      Width           =   435
   End
   Begin VB.TextBox txtAno 
      BackColor       =   &H80000014&
      Enabled         =   0   'False
      Height          =   285
      Left            =   1095
      MaxLength       =   4
      TabIndex        =   2
      Top             =   60
      Width           =   660
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   480
      Left            =   3705
      TabIndex        =   9
      Top             =   1455
      Width           =   2130
      _ExtentX        =   3757
      _ExtentY        =   847
      Custom          =   $"frmCentrodeCostos.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   450
      ControlSeparator=   80
   End
   Begin VB.Label lblCod_Item 
      Caption         =   "Centro Costos:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Index           =   0
      Left            =   210
      TabIndex        =   8
      Tag             =   "Hilado :"
      Top             =   420
      Width           =   795
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Tipo Orden :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   210
      TabIndex        =   7
      Top             =   975
      Width           =   885
   End
   Begin VB.Label Label1 
      Caption         =   "Año:"
      Height          =   210
      Left            =   225
      TabIndex        =   3
      Tag             =   "Document Type"
      Top             =   90
      Width           =   1230
   End
End
Attribute VB_Name = "frmCentrodeCostos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public sAccion As String
Public oParent As Object
Dim strSQL  As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Grabar
        Case "CANCELAR"
            Unload Me
    End Select
End Sub


Private Sub Grabar()
On Error GoTo errx
Dim sSQL As String

sSQL = "CN_MAN_CentroCostos '$','$','$','$','$','',''"
sSQL = VBsprintf(sSQL, sAccion, txtAno, txtCod_Cuenta, txtDes_Cuenta, TxtTipo_Orden)
  
ExecuteCommandSQL cCONNECT, sSQL
oParent.Buscar
Unload Me
Exit Sub

errx:
    errores err.Number
End Sub

Private Sub acbOkCancel_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Grabar
        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Private Sub txtCod_Cuenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        TxtTipo_Orden.SetFocus
    End If
End Sub


Private Sub TxtTipo_Orden_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If TxtTipo_Orden.Text = "" Then
        CmdTipOrden_Click
    Else
        strSQL = "SELECT Des_Orden as Descripción FROM CN_ORDEN WHERE TIP_ORDEN='" & TxtTipo_Orden & "'"
        TxtDes_Orden = DevuelveCampo(strSQL, cCONNECT)
    End If
    
    FunctButt1.SetFocus

End If
End Sub

Private Sub CmdTipOrden_Click()
Dim oTipo As New frmBusqGeneral
    Dim Rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    oTipo.sQuery = "SELECT Tip_Orden as Tipo, Des_Orden as Descripción FROM CN_ORDEN"
    oTipo.Cargar_Datos
    oTipo.Show 1
    If Codigo <> "" Then
        TxtTipo_Orden.Text = Codigo
        TxtDes_Orden.Text = Descripcion
        FunctButt1.SetFocus
    End If
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

