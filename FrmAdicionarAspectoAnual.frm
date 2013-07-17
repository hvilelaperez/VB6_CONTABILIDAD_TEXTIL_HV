VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmAdicionarAspectoAnual 
   Caption         =   "Adicionar - Modificar Aspecto Anual"
   ClientHeight    =   4215
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7950
   LinkTopic       =   "Form1"
   ScaleHeight     =   4215
   ScaleWidth      =   7950
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      Height          =   855
      Left            =   1800
      TabIndex        =   15
      Top             =   3240
      Width           =   4215
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   960
         TabIndex        =   8
         Top             =   240
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"FrmAdicionarAspectoAnual.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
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
      Height          =   2925
      Left            =   240
      TabIndex        =   9
      Top             =   240
      Width           =   7575
      Begin VB.TextBox txtAreaDes 
         Height          =   285
         Left            =   2760
         TabIndex        =   2
         Top             =   960
         Width           =   4335
      End
      Begin VB.TextBox txtArea 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1560
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         Top             =   960
         Width           =   1005
      End
      Begin VB.TextBox txtCuentaDes 
         Height          =   285
         Left            =   2760
         TabIndex        =   6
         Top             =   1680
         Width           =   4350
      End
      Begin VB.TextBox txtCuenta 
         Height          =   285
         Left            =   1560
         TabIndex        =   5
         Top             =   1680
         Width           =   1005
      End
      Begin VB.TextBox txtAno 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1560
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   0
         Top             =   480
         Width           =   1005
      End
      Begin VB.TextBox txtAspecto 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2760
         TabIndex        =   4
         Top             =   1320
         Width           =   4365
      End
      Begin VB.TextBox txtCodigo 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1560
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   3
         Top             =   1320
         Width           =   1005
      End
      Begin VB.TextBox txtPorcentaje 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1560
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   7
         Top             =   2040
         Width           =   1005
      End
      Begin VB.Label Label5 
         Caption         =   "Area : "
         Height          =   255
         Left            =   240
         TabIndex        =   14
         Top             =   960
         Width           =   1275
      End
      Begin VB.Label Label4 
         Caption         =   "Porcentaje :"
         Height          =   255
         Left            =   240
         TabIndex        =   13
         Top             =   2040
         Width           =   855
      End
      Begin VB.Label Label3 
         Caption         =   "Cuenta :"
         Height          =   255
         Left            =   240
         TabIndex        =   12
         Top             =   1680
         Width           =   735
      End
      Begin VB.Label Label2 
         Caption         =   "Aspecto : "
         Height          =   255
         Left            =   240
         TabIndex        =   11
         Top             =   1320
         Width           =   1275
      End
      Begin VB.Label Label1 
         Caption         =   "Año :"
         Height          =   225
         Left            =   240
         TabIndex        =   10
         Top             =   480
         Width           =   720
      End
   End
End
Attribute VB_Name = "FrmAdicionarAspectoAnual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private strSql As String
Public opcion As String
Public codigo As String
Public descripcion As String
Public cuenta As String
Public porcentaje As Double
Public anio As String
Public i As Integer
Dim valor As String

Sub cargarDatos()
If opcion = "adicionar" Then
    txtAno.Enabled = False
    txtArea.Enabled = True
    txtAreaDes.Enabled = True
    txtCodigo.Enabled = True
    txtAspecto.Enabled = True
    txtCuenta.Enabled = True
    txtCuentaDes.Enabled = True
    txtPorcentaje.Enabled = True
ElseIf opcion = "modificar" Then
     txtAno.Enabled = False
     txtArea.Enabled = False
     txtAreaDes.Enabled = False
     txtCodigo.Enabled = False
     txtAspecto.Enabled = False
     txtCuenta.Enabled = False
     txtCuentaDes.Enabled = False
     txtPorcentaje.Enabled = True
     txtAspecto.Text = DevuelveCampo("SELECT Descripcion FROM dbo.Cn_Aspectos_Costos WHERE Aspecto = '" & txtCodigo.Text & "'", cCONNECT)
     txtCuentaDes.Text = DevuelveCampo("SELECT Des_CtaCont FROM dbo.CN_PlanContable WHERE Cod_CtaCont='" & txtCuenta.Text & "' AND ano ='" & txtAno.Text & "'", cCONNECT)
     txtAreaDes.Text = DevuelveCampo("SELECT Descripcion FROM dbo.Costos_Areas WHERE Cod_Area_Costos = '" & txtArea.Text & "'", cCONNECT)
End If
End Sub


Sub desabilita()
     txtAno.Enabled = False
     txtArea.Enabled = False
     txtAreaDes.Enabled = False
     txtCodigo.Enabled = False
     txtAspecto.Enabled = False
     txtCuenta.Enabled = False
     txtCuentaDes.Enabled = False
     txtPorcentaje.Enabled = False
End Sub

Sub limpiar()
     txtArea.Text = ""
     txtAreaDes.Text = ""
     txtCodigo.Text = ""
     txtAspecto.Text = ""
     txtCuenta.Text = ""
     txtCuentaDes.Text = ""
     txtPorcentaje.Text = ""
End Sub

Sub habilita()
     txtAno.Enabled = False
     txtArea.Enabled = True
     txtAreaDes.Enabled = True
     txtCodigo.Enabled = True
     txtAspecto.Enabled = True
     txtCuenta.Enabled = True
     txtCuentaDes.Enabled = True
     txtPorcentaje.Enabled = True
End Sub




Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "GRABAR"
    
If opcion = "adicionar" Then
If txtCodigo.Text = "" Then
MsgBox "Ingrese el Aspecto ", vbExclamation, "mensaje"
Exit Sub
End If



If txtCuenta.Text = "" Then
MsgBox "Ingrese la cuenta ", vbExclamation, "mensaje"
Exit Sub
End If


If txtPorcentaje.Text = "" Then
MsgBox "Ingrese el porcentaje ", vbExclamation, "mensaje"
Exit Sub
End If

End If


If opcion = "modificar" Then
If txtPorcentaje.Text = "" Then
MsgBox "Ingrese el porcentaje ", vbExclamation, "mensaje"
Exit Sub
End If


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



Private Sub txtAno_GotFocus()
SelectionText txtAno
End Sub

Sub eliminar()
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSql As String
    Dim proc As String
    Screen.MousePointer = vbHourglass
    
     
    strSql = "EXEC cn_up_man_aspectos_costos_anual 'D','" & Trim(txtCodigo.Text) & "','" & Trim(txtCuenta.Text) & "',0,'" & Trim(txtAno.Text) & "','" & Trim(txtArea.Text) & "'"
    

    ExecuteSQL cCONNECT, strSql

    
    Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
  Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler err, "Salvar_Datos"
End Sub






Private Sub txtArea_GotFocus()
SelectionText txtArea
End Sub



Private Sub txtArea_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn And txtArea <> "" Then
        If RTrim(txtArea.Text) = "" Then
            BUSCA_AREA_0 3
        Else
            BUSCA_AREA_0 1
        End If
        txtCodigo.SetFocus
    End If
 If KeyAscii = vbKeyReturn And txtArea = "" Then
        BUSCA_AREA_0 4
        txtCodigo.SetFocus
 End If
End Sub


Private Sub txtAreaDes_GotFocus()
SelectionText txtAreaDes
End Sub

Private Sub txtAreaDes_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        BUSCA_AREA_0 3
        txtCodigo.SetFocus
    End If
End Sub



Private Sub txtAspecto_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        BUSCA_ASPECTO_0 3
        txtCuenta.SetFocus
    End If
End Sub

Private Sub txtCodigo_GotFocus()
SelectionText txtCodigo
End Sub


Sub grabar()
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSql As String
    Dim valor As String
    Screen.MousePointer = vbHourglass
    
    
    If opcion = "adicionar" Then
   
        strSql = "EXEC cn_up_man_aspectos_costos_anual 'I','" & Trim(txtCodigo.Text) & "','" & Trim(txtCuenta.Text) & "','" & Trim(txtPorcentaje.Text) & "','" & Trim(txtAno.Text) & "','" & Trim(txtArea.Text) & "'"


    ElseIf opcion = "modificar" Then
    
   
        strSql = "EXEC cn_up_man_aspectos_costos_anual 'U','" & Trim(txtCodigo.Text) & "','" & Trim(txtCuenta.Text) & "','" & Trim(txtPorcentaje.Text) & "','" & Trim(txtAno.Text) & "','" & Trim(txtArea.Text) & "'"

   End If
    
    ExecuteSQL cCONNECT, strSql

    
    Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
  Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler err, "Salvar_Datos"
End Sub


Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
 If KeyAscii = vbKeyReturn And txtCodigo <> "" Then
        If RTrim(txtCodigo.Text) = "" Then
            BUSCA_ASPECTO_0 3
        Else
            BUSCA_ASPECTO_0 1
        End If
        txtCuenta.SetFocus
    End If

 If KeyAscii = vbKeyReturn And txtCodigo = "" Then
        BUSCA_ASPECTO_0 4
         txtCuenta.SetFocus
 End If
End Sub

Private Sub txtCuenta_GotFocus()
SelectionText txtCuenta
End Sub


Private Sub txtCuenta_KeyPress(KeyAscii As Integer)
 If KeyAscii = vbKeyReturn And txtCuenta <> "" Then
        If RTrim(txtCuenta.Text) = "" Then
            BUSCA_CUENTACONTABLE_0 3
        Else
            BUSCA_CUENTACONTABLE_0 1
        End If
        txtPorcentaje.SetFocus
    End If
If KeyAscii = vbKeyReturn And txtCuenta = "" Then
         BUSCA_CUENTACONTABLE_0 4
         txtPorcentaje.SetFocus
End If
End Sub

Private Sub txtAspecto_GotFocus()
SelectionText txtAspecto
End Sub


Private Sub txtCuentaDes_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        BUSCA_CUENTACONTABLE_0 3
        txtPorcentaje.SetFocus
    End If
End Sub

Private Sub txtPorcentaje_GotFocus()
SelectionText txtPorcentaje
End Sub


Private Sub BUSCA_CUENTACONTABLE_0(tipo As Integer)
On Error GoTo errx
Dim strSql  As String

    Select Case tipo
    Case 1:
        strSql = "SELECT cod_ctacont as 'Código', des_ctacont as 'Descripción' " & _
                 "FROM CN_PLANCONTABLE WHERE ano= '" & txtAno.Text & "' and cod_ctacont  like '" & Trim(txtCuenta.Text) & "%' ORDER BY cod_ctacont "
                
    Case 2, 3:
            strSql = "SELECT cod_ctacont AS 'Código', " & _
            " des_ctacont as 'Descripción' " & _
            "FROM CN_PLANCONTABLE  " & _
            "WHERE ano= '" & txtAno.Text & "' and DES_CTACONT LIKE '%" & Trim(Me.txtCuentaDes.Text) _
            & "%' ORDER BY 2"
    Case 4:
             strSql = "SELECT Cod_CtaCont as Código, Des_CtaCont as Descripción FROM dbo.CN_PlanContable WHERE Ano='" & txtAno.Text & "' ORDER BY 2"
             
    End Select
    
    With frmBusqGeneral3
        .Caption = "Buscar Cuenta"
        .sQuery = strSql
        .CARGAR_DATOS
        Set .oParent = Me
        
        .gexLista.Columns("Código").Caption = "Código"
        .gexLista.Columns("Descripción").Caption = "Desc. Cuenta"
        
        .gexLista.Columns("Descripción").Width = 4800
                
        If .gexLista.RowCount > 1 Then
            .Show vbModal
        Else
            codigo = .gexLista.Value(.gexLista.Columns("Código").Index)
            descripcion = .gexLista.Value(.gexLista.Columns("Descripción").Index)
        End If
            
        
        If .gexLista.RowCount > 0 And Not .bCancel Then
            txtCuenta = codigo
            txtCuentaDes = descripcion
            codigo = "": descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    
errx:
    errores err.Number
End Sub



Private Sub BUSCA_ASPECTO_0(tipo As Integer)
On Error GoTo errx
Dim strSql  As String

    Select Case tipo
    Case 1:
        strSql = "SELECT Aspecto as 'Código', Descripcion as 'Descripción' " & _
                 "FROM Cn_Aspectos_Costos WHERE Aspecto  like '" & Trim(txtCodigo.Text) & "%' ORDER BY Aspecto "
                
    Case 2, 3:
            strSql = "SELECT Aspecto AS 'Código', " & _
            " Descripcion as 'Descripción' " & _
            "FROM Cn_Aspectos_Costos  " & _
            "WHERE Descripcion LIKE '%" & Trim(Me.txtAspecto.Text) _
            & "%' ORDER BY 2"
            
    Case 4:
             strSql = "SELECT Aspecto as 'Código', Descripcion as 'Descripción' FROM dbo.Cn_Aspectos_Costos ORDER BY 2"
    End Select
    
    With frmBusqGeneral3
        .Caption = "Buscar Aspecto"
        .sQuery = strSql
        .CARGAR_DATOS
        Set .oParent = Me
        
        .gexLista.Columns("Código").Caption = "Código"
        .gexLista.Columns("Descripción").Caption = "Descripcion"
        
        .gexLista.Columns("Descripción").Width = 4800
                
        If .gexLista.RowCount > 1 Then
            .Show vbModal
        Else
            codigo = .gexLista.Value(.gexLista.Columns("Código").Index)
            descripcion = .gexLista.Value(.gexLista.Columns("Descripción").Index)
        End If
            
        
        If .gexLista.RowCount > 0 And Not .bCancel Then
            txtCodigo = codigo
            txtAspecto = descripcion
            codigo = "": descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    
errx:
    errores err.Number
End Sub



Private Sub BUSCA_AREA_0(tipo As Integer)
On Error GoTo errx
Dim strSql  As String

    Select Case tipo
    Case 1:
        strSql = "SELECT Cod_Area_Costos as 'Código', Descripcion as 'Descripción' " & _
                 "FROM Costos_Areas WHERE Cod_Area_Costos  like '" & Trim(txtArea.Text) & "%' ORDER BY Cod_Area_Costos "
                
    Case 2, 3:
            strSql = "SELECT Cod_Area_Costos AS 'Código', " & _
            " Descripcion as 'Descripción' " & _
            "FROM Costos_Areas  " & _
            "WHERE Descripcion LIKE '%" & Trim(Me.txtAreaDes.Text) _
            & "%' ORDER BY 2"
            
    Case 4:
             strSql = "SELECT Cod_Area_Costos as 'Código', Descripcion as 'Descripción' FROM dbo.Costos_Areas ORDER BY 2"
    End Select
    
    With frmBusqGeneral3
        .Caption = "Buscar Area"
        .sQuery = strSql
        .CARGAR_DATOS
        Set .oParent = Me
        
        .gexLista.Columns("Código").Caption = "Código"
        .gexLista.Columns("Descripción").Caption = "Descripcion"
        
        .gexLista.Columns("Descripción").Width = 4800
                
        If .gexLista.RowCount > 1 Then
            .Show vbModal
        Else
            codigo = .gexLista.Value(.gexLista.Columns("Código").Index)
            descripcion = .gexLista.Value(.gexLista.Columns("Descripción").Index)
        End If
            
        
        If .gexLista.RowCount > 0 And Not .bCancel Then
            txtArea = codigo
            txtAreaDes = descripcion
            codigo = "": descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    
errx:
    errores err.Number
End Sub




Private Sub txtPorcentaje_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
FunctButt2.SetFocus
End If
SoloNumeros txtPorcentaje, KeyAscii, True, 2
End Sub
