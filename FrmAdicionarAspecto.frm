VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmAdicionarAspecto 
   Caption         =   "Adicionar - Modificar"
   ClientHeight    =   2235
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6540
   LinkTopic       =   "Form1"
   ScaleHeight     =   2235
   ScaleWidth      =   6540
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   1125
      Left            =   240
      TabIndex        =   2
      Top             =   360
      Width           =   5775
      Begin VB.TextBox txtCodigo 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1680
         MaxLength       =   2
         ScrollBars      =   2  'Vertical
         TabIndex        =   0
         Top             =   240
         Width           =   1005
      End
      Begin VB.TextBox txtAspecto 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1680
         TabIndex        =   1
         Top             =   600
         Width           =   3765
      End
      Begin VB.Label Label1 
         Caption         =   "Codigo :"
         Height          =   225
         Left            =   240
         TabIndex        =   5
         Top             =   270
         Width           =   720
      End
      Begin VB.Label Label2 
         Caption         =   "Aspecto : "
         Height          =   255
         Left            =   240
         TabIndex        =   4
         Top             =   600
         Width           =   1275
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1680
      TabIndex        =   3
      Top             =   1560
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmAdicionarAspecto.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "FrmAdicionarAspecto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private strSql As String
Public opcion As String
Public codigo As String
Public descripcion As String


Private Sub Form_Load()
If opcion = "adicionar" Then
    txtCodigo.Enabled = True
    txtAspecto.Enabled = True
Else
     txtCodigo.Enabled = False
     txtAspecto.Enabled = True

End If
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "GRABAR"
Dim valor As String

If txtCodigo.Text = "" Then
MsgBox "Ingrese el codigo ", vbExclamation, "mensaje"
Exit Sub
End If


If txtAspecto.Text = "" Then
MsgBox "Ingrese el Aspecto ", vbExclamation, "mensaje"
Exit Sub
End If


    valor = MsgBox("¿Esta usted seguro de realizar la transaccion?", vbInformation + vbYesNo, "Mensaje")
     If valor = vbYes Then
        grabar
        Unload Me
     End If
Case "SALIR"
    Unload Me
End Select
End Sub


Sub grabar()
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSql As String
    Dim valor As String
    Screen.MousePointer = vbHourglass
    
                
    
    If opcion = "adicionar" Then
   
        strSql = "EXEC cn_up_man_aspectos_costos 'I','" & Trim(txtCodigo.Text) & "','" & UCase(Trim(txtAspecto.Text)) & "'"


    ElseIf opcion = "modificar" Then
    
   
        strSql = "EXEC cn_up_man_aspectos_costos 'U','" & Trim(txtCodigo.Text) & "','" & UCase(Trim(txtAspecto.Text)) & "'"

   End If
    
    ExecuteSQL cCONNECT, strSql

    
    Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
  Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler err, "Salvar_Datos"
End Sub



Private Sub txtAspecto_GotFocus()
SelectionText txtAspecto
End Sub

Private Sub txtCodigo_GotFocus()
SelectionText txtCodigo
End Sub
