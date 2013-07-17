VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmShowRegistroCostosProceso 
   Caption         =   "Adicionar Documento"
   ClientHeight    =   5175
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10665
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5175
   ScaleWidth      =   10665
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Caption         =   " Inventario "
      Height          =   975
      Left            =   120
      TabIndex        =   23
      Top             =   3120
      Width           =   10400
      Begin VB.TextBox TxtInv_Final 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   5880
         MaxLength       =   14
         TabIndex        =   11
         Text            =   "0.00"
         Top             =   380
         Width           =   1200
      End
      Begin VB.TextBox TxtInv_Inicial 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   2640
         MaxLength       =   14
         TabIndex        =   10
         Text            =   "0.00"
         Top             =   380
         Width           =   1200
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         Caption         =   "Inventario Final :"
         Height          =   195
         Index           =   12
         Left            =   4395
         TabIndex        =   25
         Top             =   390
         Width           =   1170
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         Caption         =   "Inventario Inicial :"
         Height          =   195
         Index           =   11
         Left            =   240
         TabIndex        =   24
         Top             =   390
         Width           =   1245
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   " Gatos Indirectos "
      Height          =   975
      Left            =   120
      TabIndex        =   19
      Top             =   1920
      Width           =   10400
      Begin VB.TextBox TxtGas_MatSum_Indirecto 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   2640
         MaxLength       =   14
         TabIndex        =   7
         Text            =   "0.00"
         Top             =   380
         Width           =   1200
      End
      Begin VB.TextBox TxtGas_ManObr_Indirecto 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   5880
         MaxLength       =   14
         TabIndex        =   8
         Text            =   "0.00"
         Top             =   360
         Width           =   1200
      End
      Begin VB.TextBox TxtGas_Otr_Indirecto 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   9000
         MaxLength       =   14
         TabIndex        =   9
         Text            =   "0.00"
         Top             =   380
         Width           =   1200
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         Caption         =   "Materiales y Suministros :"
         Height          =   195
         Index           =   10
         Left            =   240
         TabIndex        =   22
         Top             =   390
         Width           =   1770
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         Caption         =   "Mano de Obra :"
         Height          =   195
         Index           =   9
         Left            =   4395
         TabIndex        =   21
         Top             =   390
         Width           =   1110
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         Caption         =   "Otros Gastos:"
         Height          =   195
         Index           =   8
         Left            =   7725
         TabIndex        =   20
         Top             =   390
         Width           =   960
      End
   End
   Begin VB.Frame FrmDirectos 
      Caption         =   " Costos Directos "
      Height          =   975
      Left            =   120
      TabIndex        =   15
      Top             =   720
      Width           =   10400
      Begin VB.TextBox TxtCos_Otr_Directo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   9000
         MaxLength       =   14
         TabIndex        =   6
         Text            =   "0.00"
         Top             =   360
         Width           =   1200
      End
      Begin VB.TextBox TxtCos_ManObr_Directo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   5880
         MaxLength       =   14
         TabIndex        =   5
         Text            =   "0.00"
         Top             =   360
         Width           =   1200
      End
      Begin VB.TextBox TxtCos_MatSum_Directo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   2640
         MaxLength       =   14
         TabIndex        =   4
         Text            =   "0.00"
         Top             =   380
         Width           =   1200
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         Caption         =   "Otros Costos :"
         Height          =   195
         Index           =   7
         Left            =   7725
         TabIndex        =   18
         Top             =   390
         Width           =   990
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         Caption         =   "Mano de Obra :"
         Height          =   195
         Index           =   6
         Left            =   4400
         TabIndex        =   17
         Top             =   390
         Width           =   1110
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         Caption         =   "Materiales y Suministros :"
         Height          =   195
         Index           =   5
         Left            =   240
         TabIndex        =   16
         Top             =   390
         Width           =   1770
      End
   End
   Begin VB.TextBox TxtDes_Proceso 
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   6600
      MaxLength       =   50
      TabIndex        =   3
      Top             =   255
      Width           =   3910
   End
   Begin VB.TextBox TxtDes_Periodo 
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   2160
      MaxLength       =   50
      TabIndex        =   1
      Top             =   240
      Width           =   1785
   End
   Begin VB.TextBox TxtCod_Proceso 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   6000
      MaxLength       =   3
      TabIndex        =   2
      Top             =   255
      Width           =   550
   End
   Begin VB.TextBox TxtCod_Periodo 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   1560
      MaxLength       =   2
      TabIndex        =   0
      Top             =   240
      Width           =   550
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   8220
      TabIndex        =   12
      Top             =   4335
      Width           =   2280
      _ExtentX        =   4022
      _ExtentY        =   1191
      Custom          =   $"frmShowRegistroCostosProceso.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1100
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   675
      Left            =   120
      TabIndex        =   26
      Top             =   4335
      Width           =   2490
      _ExtentX        =   4392
      _ExtentY        =   1191
      Custom          =   $"frmShowRegistroCostosProceso.frx":0090
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000006&
      X1              =   75
      X2              =   10540
      Y1              =   4200
      Y2              =   4200
   End
   Begin VB.Label Lbl1 
      AutoSize        =   -1  'True
      Caption         =   "Proceso :"
      Height          =   195
      Index           =   2
      Left            =   4545
      TabIndex        =   14
      Top             =   270
      Width           =   675
   End
   Begin VB.Label Lbl1 
      AutoSize        =   -1  'True
      Caption         =   "Periodo :"
      Height          =   195
      Index           =   0
      Left            =   105
      TabIndex        =   13
      Top             =   240
      Width           =   630
   End
End
Attribute VB_Name = "frmShowRegistroCostosProceso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vAno As String
Public vAccion As String
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim strSQL As String

Sub MUESTRA_PERIODO(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                strSQL = "SELECT Nom_Periodo FROM CN_Periodos WHERE Periodo = '" & TxtCod_Periodo.Text & "'"
                TxtDes_Periodo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                TxtCod_Proceso.SelStart = 0: TxtCod_Proceso.SelLength = 50: TxtCod_Proceso.SetFocus
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT Periodo, Nom_Periodo FROM CN_Periodos WHERE Nom_Periodo LIKE '%" & TxtDes_Periodo.Text & "%'"
                Else
                    oTipo.sQuery = "EXEC CN_MUESTRA_PERIODOS_TRABAJO '" & vAno & "',''"
                End If
                
                oTipo.CARGAR_DATOS
                oTipo.Show 1
                If Codigo <> "" Then
                    TxtCod_Periodo.Text = Trim(Codigo)
                    TxtDes_Periodo.Text = Trim(Descripcion)
                    TxtCod_Proceso.SelStart = 0: TxtCod_Proceso.SelLength = 50: TxtCod_Proceso.SetFocus
                End If
                Codigo = "": Descripcion = ""
                Set oTipo = Nothing
                Set Rs = Nothing
    End Select
End Sub

Sub MUESTRA_PROCESO(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                strSQL = "SELECT Des_Proceso FROM Cn_Costos_Proceso WHERE Cod_Proceso = '" & TxtCod_Proceso.Text & "'"
                TxtDes_Proceso.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                TxtCos_MatSum_Directo.SelStart = 0: TxtCos_MatSum_Directo.SelLength = 50: TxtCos_MatSum_Directo.SetFocus
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT Cod_Proceso, Des_Proceso FROM Cn_Costos_Proceso WHERE Des_Proceso LIKE '%" & TxtDes_Proceso.Text & "%' ORDER BY Des_Proceso"
                Else
                    oTipo.sQuery = "SELECT Cod_Proceso, Des_Proceso FROM Cn_Costos_Proceso ORDER BY Des_Proceso"
                End If
                
                oTipo.CARGAR_DATOS
                oTipo.Show 1
                If Codigo <> "" Then
                    TxtCod_Proceso.Text = Trim(Codigo)
                    TxtDes_Proceso.Text = Trim(Descripcion)
                    TxtCos_MatSum_Directo.SelStart = 0: TxtCos_MatSum_Directo.SelLength = 50: TxtCos_MatSum_Directo.SetFocus
                End If
                Codigo = "": Descripcion = ""
                Set oTipo = Nothing
                Set Rs = Nothing
    End Select
End Sub

Private Sub Form_Unload(Cancel As Integer)
    frmShowRegistroCostosDetalle.vAno = vAno
    frmShowRegistroCostosDetalle.Actualiza_Costo_Produccion_Ano
    frmShowRegistroCostosDetalle.Buscar
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GUARDAR"
        
            If MsgBox("Esta seguro de Guardar el registro ??", vbQuestion + vbYesNo, "Aviso") = vbNo Then Exit Sub
            Call Grabar
                        
        Case "SALIR"
            Unload Me
    End Select
End Sub
Private Sub Grabar()
On Error GoTo errx:
Dim sSQL As String

sSQL = "UP_MANT_CN_REGISTRO_COSTOS_PROCESO_MENSUAL '$','$','$', '$', $, $, $, $, $, $, $, $, '$'"
sSQL = VBsprintf(sSQL, vAccion, vAno, TxtCod_Periodo.Text, TxtCod_Proceso.Text, CDbl(TxtCos_MatSum_Directo.Text), CDbl(TxtCos_ManObr_Directo.Text), CDbl(TxtCos_Otr_Directo.Text), CDbl(TxtGas_MatSum_Indirecto.Text), CDbl(TxtGas_ManObr_Indirecto.Text), CDbl(TxtGas_Otr_Indirecto.Text), CDbl(TxtInv_Inicial.Text), CDbl(TxtInv_Final.Text), vusu)

ExecuteSQL cCONNECT, sSQL

MsgBox "Registro Almacenado Correctamente..", vbInformation, Me.Caption
If vAccion = "I" Then
    frmShowRegistroCostosDetalle.vAno = vAno
    frmShowRegistroCostosDetalle.Buscar
    Call Limpiar
Else
    Unload Me
End If

Exit Sub
errx:
    errores err.Number
End Sub

Private Sub Limpiar()
    TxtCos_MatSum_Directo.Text = "0.00"
    TxtCos_ManObr_Directo.Text = "0.00"
    TxtCos_Otr_Directo.Text = "0.00"
    
    TxtGas_MatSum_Indirecto.Text = "0.00"
    TxtGas_ManObr_Indirecto.Text = "0.00"
    TxtGas_Otr_Indirecto.Text = "0.00"
    
    TxtInv_Inicial.Text = "0.00"
    TxtInv_Final.Text = "0.00"
    
    TxtCod_Periodo.SelStart = 0: TxtCod_Periodo.SelLength = 50: TxtCod_Periodo.SetFocus
End Sub

Private Sub TxtCod_Periodo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Trim(TxtCod_Periodo.Text) = "" Then
             Call MUESTRA_PERIODO(3)
        Else
            Call MUESTRA_PERIODO(1)
        End If
    Else
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
End Sub

Private Sub TxtCod_Proceso_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Trim(TxtCod_Proceso.Text) = "" Then
             Call MUESTRA_PROCESO(3)
        Else
            Call MUESTRA_PROCESO(1)
        End If
    Else
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
End Sub

Private Sub TxtCos_ManObr_Directo_GotFocus()
    TxtCos_ManObr_Directo.Text = Format(TxtCos_ManObr_Directo.Text, "###0.00")
End Sub
Private Sub TXtCos_ManObr_Directo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Len(TxtCos_ManObr_Directo) > 0 Then
        TxtCos_Otr_Directo.SelStart = 0: TxtCos_Otr_Directo.SelLength = 50: TxtCos_Otr_Directo.SetFocus
    Else
        Call SoloNumeros(TxtCos_ManObr_Directo, KeyAscii, True, 2)
    End If
End Sub
Private Sub TxtCos_ManObr_Directo_LostFocus()
    TxtCos_ManObr_Directo.Text = Format(TxtCos_ManObr_Directo.Text, "#,##0.00")
End Sub

Private Sub TxtCos_MatSum_Directo_GotFocus()
    TxtCos_MatSum_Directo.Text = Format(TxtCos_MatSum_Directo.Text, "###0.00")
End Sub
Private Sub TxtCos_MatSum_Directo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Len(TxtCos_MatSum_Directo) > 0 Then
        TxtCos_ManObr_Directo.SelStart = 0: TxtCos_ManObr_Directo.SelLength = 50: TxtCos_ManObr_Directo.SetFocus
    Else
        Call SoloNumeros(TxtCos_MatSum_Directo, KeyAscii, True, 2)
    End If
End Sub
Private Sub TxtCos_MatSum_Directo_LostFocus()
    TxtCos_MatSum_Directo.Text = Format(TxtCos_MatSum_Directo.Text, "#,##0.00")
End Sub

Private Sub TxtCos_Otr_Directo_GotFocus()
    TxtCos_Otr_Directo.Text = Format(TxtCos_Otr_Directo.Text, "###0.00")
End Sub
Private Sub TxtCos_Otr_Directo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Len(TxtCos_Otr_Directo) > 0 Then
        TxtGas_MatSum_Indirecto.SelStart = 0: TxtGas_MatSum_Indirecto.SelLength = 50: TxtGas_MatSum_Indirecto.SetFocus
    Else
        Call SoloNumeros(TxtCos_Otr_Directo, KeyAscii, True, 2)
    End If
End Sub
Private Sub TxtCos_Otr_Directo_LostFocus()
    TxtCos_Otr_Directo.Text = Format(TxtCos_Otr_Directo.Text, "#,##0.00")
End Sub

Private Sub TxtDes_Periodo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Trim(TxtCod_Periodo.Text) = "" Then
             Call MUESTRA_PERIODO(3)
        Else
            Call MUESTRA_PERIODO(2)
        End If
    Else
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
End Sub

Private Sub TxtDes_Proceso_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Trim(TxtDes_Proceso.Text) = "" Then
            Call MUESTRA_PROCESO(3)
        Else
            Call MUESTRA_PROCESO(2)
        End If
    Else
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
End Sub

Private Sub TxtGas_ManObr_Indirecto_GotFocus()
    TxtGas_ManObr_Indirecto.Text = Format(TxtGas_ManObr_Indirecto.Text, "###0.00")
End Sub
Private Sub TxtGas_ManObr_Indirecto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Len(TxtGas_ManObr_Indirecto) > 0 Then
        TxtGas_Otr_Indirecto.SelStart = 0: TxtGas_Otr_Indirecto.SelLength = 50: TxtGas_Otr_Indirecto.SetFocus
    Else
        Call SoloNumeros(TxtGas_ManObr_Indirecto, KeyAscii, True, 2)
    End If
End Sub
Private Sub TxtGas_ManObr_Indirecto_LostFocus()
    TxtGas_ManObr_Indirecto.Text = Format(TxtGas_ManObr_Indirecto.Text, "#,##0.00")
End Sub

Private Sub TxtGas_MatSum_Indirecto_GotFocus()
    TxtGas_MatSum_Indirecto.Text = Format(TxtGas_MatSum_Indirecto.Text, "###0.00")
End Sub
Private Sub TxtGas_MatSum_Indirecto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Len(TxtGas_MatSum_Indirecto) > 0 Then
        TxtGas_ManObr_Indirecto.SelStart = 0: TxtGas_ManObr_Indirecto.SelLength = 50: TxtGas_ManObr_Indirecto.SetFocus
    Else
        Call SoloNumeros(TxtGas_MatSum_Indirecto, KeyAscii, True, 2)
    End If
End Sub
Private Sub TxtGas_MatSum_Indirecto_LostFocus()
    TxtGas_MatSum_Indirecto.Text = Format(TxtGas_MatSum_Indirecto.Text, "#,##0.00")
End Sub

Private Sub TxtGas_Otr_Indirecto_GotFocus()
    TxtGas_Otr_Indirecto.Text = Format(TxtGas_Otr_Indirecto.Text, "###0.00")
End Sub
Private Sub TxtGas_Otr_Indirecto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Len(TxtGas_Otr_Indirecto) > 0 Then
        TxtInv_Inicial.SelStart = 0: TxtInv_Inicial.SelLength = 50: TxtInv_Inicial.SetFocus
    Else
        Call SoloNumeros(TxtGas_Otr_Indirecto, KeyAscii, True, 2)
    End If
End Sub
Private Sub TxtGas_Otr_Indirecto_LostFocus()
    TxtGas_Otr_Indirecto.Text = Format(TxtGas_Otr_Indirecto.Text, "#,##0.00")
End Sub

Private Sub TxtInv_Final_GotFocus()
    TxtInv_Final.Text = Format(TxtInv_Final.Text, "###0.00")
End Sub
Private Sub TxtInv_Final_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Len(TxtInv_Final) > 0 Then
        FunctButt1.SetFocus
    Else
        Call SoloNumeros(TxtInv_Final, KeyAscii, True, 2)
    End If
End Sub
Private Sub TxtInv_Final_LostFocus()
    TxtInv_Final.Text = Format(TxtInv_Final.Text, "#,##0.00")
End Sub

Private Sub TxtInv_Inicial_GotFocus()
    TxtInv_Inicial.Text = Format(TxtInv_Inicial.Text, "###0.00")
End Sub
Private Sub TxtInv_Inicial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Len(TxtInv_Inicial) > 0 Then
        TxtInv_Final.SelStart = 0: TxtInv_Final.SelLength = 50: TxtInv_Final.SetFocus
    Else
        Call SoloNumeros(TxtInv_Inicial, KeyAscii, True, 2)
    End If
End Sub
Private Sub TxtInv_Inicial_LostFocus()
    TxtInv_Inicial.Text = Format(TxtInv_Inicial.Text, "#,##0.00")
End Sub
