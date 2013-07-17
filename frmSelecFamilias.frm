VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmSelecFamilias 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Seleccionar Familias"
   ClientHeight    =   5010
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5520
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5010
   ScaleWidth      =   5520
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox ChkTodo 
      Alignment       =   1  'Right Justify
      Caption         =   "Seleccionar Todo"
      Height          =   255
      Left            =   3840
      TabIndex        =   3
      Top             =   4200
      Width           =   1575
   End
   Begin VB.Frame Frame2 
      Caption         =   "Familias"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4140
      Left            =   60
      TabIndex        =   1
      Top             =   60
      Width           =   5355
      Begin VB.ListBox LstFamilias 
         Height          =   3210
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   0
         Top             =   270
         Width           =   5085
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1440
      TabIndex        =   2
      Top             =   4440
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "0~0~ACEPTAR~True~True~&Aceptar~0~0~1~~0~False~False~&Aceptar~~1~0~CANCELAR~True~True~&Cancelar~0~0~2~~0~False~False~&Cancelar~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmSelecFamilias"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sFam As String
Public ExisteHilo As String
Dim strSQL As String, rstLista As ADODB.Recordset
Public vCod_Almacen As String

Private Sub ChkTodo_Click()
Dim Contador As Integer
If ChkTodo Then
    If LstFamilias.ListCount < 1 Then
        Exit Sub
    End If
    For Contador = 0 To LstFamilias.ListCount - 1
        LstFamilias.Selected(Contador) = True
    Next
Else
    If LstFamilias.ListCount < 1 Then
        Exit Sub
    End If
    For Contador = 0 To LstFamilias.ListCount - 1
        LstFamilias.Selected(Contador) = False
    Next
End If
End Sub

Private Sub Form_Load()
'    LlenaCombo LstFamilias, "SELECT Des_FamItem + SPACE(100) + Cod_FamItem FROM LG_FAMITE ORDER BY 1", cConnect
End Sub

Public Function Cadena_Fam(ByRef pListBox As Object) As String
Dim Contador As Integer
Dim Cadena As String    'Este es el prov del resultado
    
    Cadena = ""
    If pListBox.ListCount < 1 Then
        Cadena_Fam = ""
        Exit Function
    End If
    For Contador = 0 To pListBox.ListCount - 1
        If pListBox.Selected(Contador) Then
            'If Trim(Right(pListBox.List(Contador), 3)) = "HI" Then
            '    ExisteHilo = "S"
            '    Cadena = "." & Trim(Right(pListBox.List(Contador), 3)) & "."
            '    Cadena_Fam = Cadena
            '    Exit Function
            'End If
            Cadena = Cadena & Mid(pListBox.List(Contador), 1, 3) & ","
        End If
    Next
    Cadena = Trim(Cadena)
    If Cadena <> "" Then
        Cadena = Mid(Cadena, 1, Len(Cadena) - 1)
    End If
    ExisteHilo = "N"
    Cadena_Fam = Cadena
    
End Function

Private Sub Form_Unload(Cancel As Integer)
    If Me.Visible Then
        Me.Hide
        Cancel = 200
    End If
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "ACEPTAR"
        sFam = Cadena_Fam(LstFamilias)
        Unload Me
    Case "CANCELAR"
        sFam = ""
        Unload Me
    End Select
End Sub

Private Sub LstFamilias_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then SendKeys "{TAB}"
End Sub

Sub carga_lista()
    LlenaCombo LstFamilias, "CN_MUESTRA_TIPODIARIO", cCONNECT
End Sub
