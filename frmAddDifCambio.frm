VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAddDifCambio 
   Caption         =   "Tipos de Cambios"
   ClientHeight    =   3435
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7920
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   3435
   ScaleWidth      =   7920
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   3420
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   7920
      Begin VB.Frame Frame3 
         Caption         =   "Compras"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1065
         Left            =   180
         TabIndex        =   17
         Top             =   630
         Width           =   7575
         Begin VB.TextBox txtyencomp 
            Height          =   300
            Left            =   6255
            TabIndex        =   22
            Text            =   "0"
            Top             =   630
            Width           =   1170
         End
         Begin VB.TextBox txtfrancoscomp 
            Height          =   300
            Left            =   3750
            TabIndex        =   21
            Text            =   "0"
            Top             =   660
            Width           =   1170
         End
         Begin VB.TextBox txteuroscomp 
            Height          =   300
            Left            =   3810
            TabIndex        =   20
            Text            =   "0"
            Top             =   180
            Width           =   1170
         End
         Begin VB.TextBox txtmarcoscomp 
            Height          =   300
            Left            =   1275
            TabIndex        =   19
            Text            =   "0"
            Top             =   675
            Width           =   1170
         End
         Begin VB.TextBox txtdolarComp 
            BeginProperty DataFormat 
               Type            =   0
               Format          =   "0"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   10250
               SubFormatType   =   0
            EndProperty
            Height          =   300
            Left            =   1275
            TabIndex        =   18
            Text            =   "0"
            Top             =   210
            Width           =   1170
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Yen :"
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
            Left            =   5280
            TabIndex        =   27
            Top             =   675
            Width           =   735
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Francos :"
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
            Left            =   2670
            TabIndex        =   26
            Top             =   705
            Width           =   1035
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Euros :"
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
            Left            =   2670
            TabIndex        =   25
            Top             =   225
            Width           =   855
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Marcos :"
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
            Left            =   150
            TabIndex        =   24
            Top             =   720
            Width           =   975
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Dolar :"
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
            Left            =   165
            TabIndex        =   23
            Top             =   255
            Width           =   810
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Ventas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1065
         Left            =   180
         TabIndex        =   6
         Top             =   1680
         Width           =   7575
         Begin VB.TextBox txtdolar 
            BeginProperty DataFormat 
               Type            =   0
               Format          =   "0"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   10250
               SubFormatType   =   0
            EndProperty
            Height          =   300
            Left            =   1275
            TabIndex        =   11
            Text            =   "0"
            Top             =   210
            Width           =   1170
         End
         Begin VB.TextBox txtmarcos 
            Height          =   300
            Left            =   1275
            TabIndex        =   10
            Text            =   "0"
            Top             =   675
            Width           =   1170
         End
         Begin VB.TextBox txteuros 
            Height          =   300
            Left            =   3810
            TabIndex        =   9
            Text            =   "0"
            Top             =   180
            Width           =   1170
         End
         Begin VB.TextBox txtfrancos 
            Height          =   300
            Left            =   3750
            TabIndex        =   8
            Text            =   "0"
            Top             =   660
            Width           =   1170
         End
         Begin VB.TextBox txtyen 
            Height          =   300
            Left            =   6255
            TabIndex        =   7
            Text            =   "0"
            Top             =   630
            Width           =   1170
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Dolar :"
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
            Left            =   165
            TabIndex        =   16
            Top             =   255
            Width           =   810
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Marcos :"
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
            Left            =   150
            TabIndex        =   15
            Top             =   720
            Width           =   975
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Euros :"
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
            Left            =   2670
            TabIndex        =   14
            Top             =   225
            Width           =   855
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Francos :"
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
            Left            =   2670
            TabIndex        =   13
            Top             =   705
            Width           =   1035
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Yen :"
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
            Left            =   5280
            TabIndex        =   12
            Top             =   675
            Width           =   735
         End
      End
      Begin VB.TextBox txtPeriodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2670
         MaxLength       =   2
         TabIndex        =   1
         Top             =   315
         Width           =   660
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   2640
         TabIndex        =   2
         Top             =   2820
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmAddDifCambio.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin MSComCtl2.DTPicker DTPFecha 
         Height          =   300
         Left            =   5040
         TabIndex        =   5
         Top             =   285
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   529
         _Version        =   393216
         Format          =   60293121
         CurrentDate     =   38325
      End
      Begin VB.Label lblCod_Item 
         Caption         =   "Fecha :"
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
         Index           =   0
         Left            =   4260
         TabIndex        =   4
         Tag             =   "Hilado :"
         Top             =   300
         Width           =   795
      End
      Begin VB.Label Label2 
         Caption         =   "Periodo :"
         Height          =   210
         Left            =   1710
         TabIndex        =   3
         Tag             =   "Document Type"
         Top             =   330
         Width           =   690
      End
   End
End
Attribute VB_Name = "frmAddDifCambio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public sano As String
Public speriodo As String
Public sAccion As String
Public oParent As Object
Dim strSQL  As String

Private Sub DTPFecha_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)
If KeyCode = 13 Then
    txtdolar.SetFocus
End If
End Sub
Public Sub cargarDatos()
Dim d As Date
d = CDate("01" & "/" & speriodo & "/" & sano)
d = DateAdd("m", 1, d)
d = DateAdd("d", -1, d)
DTPFecha.Value = d
txtPeriodo.Text = speriodo
End Sub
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



sSQL = "CN_MAN_Dif_Cambio '$','$','$','$',$,$,$,$,$,$,$,$,$,$,'$','$'"
sSQL = VBsprintf(sSQL, sAccion, sano, txtPeriodo, DTPFecha, txtdolar, txteuros, txtmarcos, txtfrancos, txtyencomp, txtdolarComp, txteuroscomp, txtmarcoscomp, txtfrancoscomp, txtyencomp, vusu, Date)
  
  
ExecuteCommandSQL cCONNECT, sSQL
oParent.Buscar
Unload Me
Exit Sub

errx:
    errores err.Number
End Sub

'Private Sub txtCod_Cuenta_KeyPress(KeyAscii As Integer)
'    If KeyAscii = vbKeyReturn Then
'        TxtTipo_Orden.SetFocus
'    End If
'End Sub


'Private Sub TxtTipo_Orden_KeyPress(KeyAscii As Integer)
'If KeyAscii = 13 Then
'    If TxtTipo_Orden.Text = "" Then
'        CmdTipOrden_Click
'    Else
'        strSQL = "SELECT Des_Orden as Descripción FROM CN_ORDEN WHERE TIP_ORDEN='" & TxtTipo_Orden & "'"
'        TxtDes_Orden = DevuelveCampo(strSQL, cCONNECT)
'    End If
'
'    FunctButt1.SetFocus
'
'End If
'End Sub

'Private Sub CmdTipOrden_Click()
'Dim oTipo As New frmBusqGeneral
'    Dim Rs As New ADODB.Recordset
'    Set oTipo.oParent = Me
'    oTipo.sQuery = "SELECT Tip_Orden as Tipo, Des_Orden as Descripción FROM CN_ORDEN"
'    oTipo.Cargar_Datos
'    oTipo.Show 1
'    If Codigo <> "" Then
'        TxtTipo_Orden.Text = Codigo
'        TxtDes_Orden.Text = Descripcion
'        FunctButt1.SetFocus
'    End If
'    Set oTipo = Nothing
'    Set Rs = Nothing
'End Sub

Private Sub txtdolar_GotFocus()
SelectionText txtdolar
End Sub

Private Sub txtdolar_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txteuros.SetFocus
End If
End Sub

Private Sub txteuros_GotFocus()
SelectionText txteuros
End Sub

Private Sub txteuros_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   txtmarcos.SetFocus
End If
End Sub

Private Sub txtfrancos_GotFocus()
SelectionText txtfrancos
End Sub

Private Sub txtfrancos_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtyen.SetFocus
End If
End Sub

Private Sub txtmarcos_GotFocus()
SelectionText txtmarcos
End Sub

Private Sub txtmarcos_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   txtfrancos.SetFocus
End If
End Sub
Private Sub txtPeriodo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtdolar.SetFocus
End If
End Sub

Private Sub txtyen_GotFocus()
SelectionText txtyen
End Sub

Private Sub txtyen_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    FunctButt1.SetFocus
End If
End Sub
