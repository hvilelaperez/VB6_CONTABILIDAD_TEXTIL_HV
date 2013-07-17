VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmTransferenciaSaldosContables 
   Caption         =   "Transferencia de Saldos Contables para Apertura"
   ClientHeight    =   1710
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5355
   LinkTopic       =   "Form1"
   ScaleHeight     =   1710
   ScaleWidth      =   5355
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   852
      Left            =   1020
      TabIndex        =   2
      Top             =   60
      Width           =   3132
      Begin VB.TextBox txtAno 
         Height          =   288
         Left            =   1680
         TabIndex        =   0
         Top             =   360
         Width           =   972
      End
      Begin VB.Label Label1 
         Caption         =   "Del Año (Origen)   : "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Left            =   240
         TabIndex        =   3
         Top             =   240
         Width           =   1455
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   1380
      TabIndex        =   1
      Top             =   1020
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmTransferenciaSaldosContables.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   1020
      Top             =   1020
      _cx             =   677
      _cy             =   677
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmTransferenciaSaldosContables"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    txtAno.Text = sAnoContableVigente
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo dprDepurar

Select Case ActionName

Case Is = "GRABAR"
  If MsgBox("Desea transferir Saldos de Cierre del año : " & Me.txtAno, vbYesNo, "AVISO") = vbYes Then
    Grabar
    MsgBox "El Proceso ha terminado satisfactoriamente", vbInformation, "AVISO"
    Unload Me
  End If
Case Is = "CANCELAR"
  Unload Me
End Select

Exit Sub

dprDepurar:

errores err.Number

End Sub

Sub Grabar()
 
Dim rs As New ADODB.Recordset
 
strSQL = "CN_TRANSFERENCIA_DE_SALDOS_AL_CIERRE_ANO '" & Me.txtAno & "'"

ExecuteCommandSQL cCONNECT, strSQL

       
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Me.FunctButt2.SetFocus
    End If
End Sub


