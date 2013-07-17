VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmCierreAnualContable 
   Caption         =   "Cierre Anual Contable"
   ClientHeight    =   1560
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3750
   LinkTopic       =   "Form1"
   ScaleHeight     =   1560
   ScaleWidth      =   3750
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   852
      Left            =   240
      TabIndex        =   0
      Top             =   0
      Width           =   3132
      Begin VB.TextBox txtAno 
         Height          =   288
         Left            =   1680
         TabIndex        =   1
         Top             =   360
         Width           =   972
      End
      Begin VB.Label Label1 
         Caption         =   "Año a Cerrar : "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   240
         TabIndex        =   2
         Top             =   180
         Width           =   1095
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   516
      Left            =   600
      TabIndex        =   3
      Top             =   960
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmCierreAnualContable.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   960
      _cx             =   677
      _cy             =   677
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmCierreAnualContable"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo dprDepurar

Select Case ActionName

Case Is = "GRABAR"
  If MsgBox("Desea Cerrar este año  : " & Me.txtAno, vbYesNo, "AVISO") = vbYes Then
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
 
strSQL = "CN_CIERRE_ANO    '" & Me.txtAno & "'"

ExecuteCommandSQL cCONNECT, strSQL

       
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Me.FunctButt2.SetFocus
    End If
End Sub

