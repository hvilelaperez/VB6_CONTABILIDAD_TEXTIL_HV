VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmAsoCtaCost 
   Caption         =   "Asociacion Cuenta Costo - Hilanderia"
   ClientHeight    =   4680
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8295
   LinkTopic       =   "Form1"
   ScaleHeight     =   4680
   ScaleWidth      =   8295
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraAdicionar 
      Height          =   2715
      Left            =   1020
      TabIndex        =   7
      Top             =   900
      Width           =   6555
      Begin VB.TextBox TxtGlosa 
         Height          =   315
         Left            =   1110
         TabIndex        =   20
         Top             =   1710
         Width           =   5295
      End
      Begin VB.Frame Fra_Almacen 
         Height          =   555
         Left            =   90
         TabIndex        =   18
         Top             =   420
         Visible         =   0   'False
         Width           =   6345
         Begin VB.TextBox TxtNom_Almacen 
            Height          =   315
            Left            =   2280
            TabIndex        =   10
            Top             =   150
            Width           =   4035
         End
         Begin VB.TextBox TxtCod_Almacen 
            Height          =   315
            Left            =   1020
            TabIndex        =   9
            Top             =   150
            Width           =   1275
         End
         Begin VB.Label Label4 
            Caption         =   "Almacén :"
            Height          =   255
            Left            =   60
            TabIndex        =   19
            Top             =   210
            Width           =   765
         End
      End
      Begin VB.OptionButton OptAlm_Varios 
         Caption         =   "Almacén "
         Height          =   225
         Left            =   3450
         TabIndex        =   17
         Top             =   240
         Width           =   1035
      End
      Begin VB.OptionButton OptAlm_Fardos 
         Caption         =   "Almacén Fardos"
         Height          =   225
         Left            =   1620
         TabIndex        =   16
         Top             =   240
         Value           =   -1  'True
         Width           =   1455
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   2010
         TabIndex        =   15
         Top             =   2100
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmAsoCtaCost.frx":0000
         Orientacion     =   0
         Style           =   1
         Language        =   1
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.TextBox txtCuentaDes 
         Height          =   285
         Left            =   2400
         TabIndex        =   13
         Top             =   1350
         Width           =   4020
      End
      Begin VB.TextBox txtCuenta 
         Height          =   285
         Left            =   1110
         TabIndex        =   12
         Top             =   1350
         Width           =   1290
      End
      Begin VB.ComboBox CmbTipMov 
         Height          =   315
         Left            =   1110
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   960
         Width           =   5325
      End
      Begin VB.Label Label5 
         Caption         =   "Glosa :"
         Height          =   255
         Left            =   120
         TabIndex        =   21
         Top             =   1740
         Width           =   765
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Contrapartida"
         Height          =   195
         Left            =   120
         TabIndex        =   14
         Top             =   1380
         Width           =   945
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Mov."
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   8
         Tag             =   "Document Type"
         Top             =   1020
         Width           =   720
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   60
      TabIndex        =   6
      Top             =   4110
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"frmAsoCtaCost.frx":0097
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX gexPlan 
      Height          =   3495
      Left            =   60
      TabIndex        =   5
      Top             =   510
      Width           =   8190
      _ExtentX        =   14446
      _ExtentY        =   6165
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      BackColorBkg    =   -2147483624
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmAsoCtaCost.frx":016F
      FormatStyle(2)  =   "frmAsoCtaCost.frx":02A7
      FormatStyle(3)  =   "frmAsoCtaCost.frx":0357
      FormatStyle(4)  =   "frmAsoCtaCost.frx":040B
      FormatStyle(5)  =   "frmAsoCtaCost.frx":04E3
      FormatStyle(6)  =   "frmAsoCtaCost.frx":059B
      FormatStyle(7)  =   "frmAsoCtaCost.frx":067B
      ImageCount      =   0
      PrinterProperties=   "frmAsoCtaCost.frx":069B
   End
   Begin VB.Label lblCuentaDes 
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   4485
      TabIndex        =   4
      Top             =   90
      Width           =   3765
   End
   Begin VB.Label lblCuenta 
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   3090
      TabIndex        =   3
      Top             =   90
      Width           =   1395
   End
   Begin VB.Label lblAno 
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   660
      TabIndex        =   2
      Top             =   90
      Width           =   1035
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Año"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   0
      Left            =   150
      TabIndex        =   1
      Tag             =   "Document Type"
      Top             =   150
      Width           =   345
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Cta Contable"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   1920
      TabIndex        =   0
      Top             =   150
      Width           =   1110
   End
End
Attribute VB_Name = "frmAsoCtaCost"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Ano As String, cuenta As String
Public Codigo As String, Descripcion As String
Dim strSQL  As String

Private Sub Form_Load()
strSQL = "SELECT Cod_TipMov , Descripcion FROM HI_Tiposmov WHERE tip_item='F' "
Call LlenaCombo(Me.CmbTipMov, strSQL, cCONNECT)
Call Buscar
fraAdicionar.Visible = False
End Sub

Sub Buscar()
On Error GoTo lblError
'''''''    strSQL = "EXEC CN_MUESTRA_CUENTAS_ASOCIADAS_COSTOS_CONTRAPARTIDAS_FARDOS '" & Ano & "','" & cuenta & "'"
    strSQL = "EXEC CN_MUESTRA_CUENTAS_ASOCIADAS_COSTOS_CONTRAPARTIDA '" & Ano & "','" & cuenta & "'"
    
    Set gexPlan.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    gexPlan.Columns("Ano").Visible = False
    gexPlan.Columns("Cod_CtaCont").Visible = False
    gexPlan.Columns("Des_CtaCont").Visible = False
    gexPlan.Columns("Cod_TipMov").Width = "1000"
    gexPlan.Columns("Des_TipMov").Width = "3000"
    gexPlan.Columns("Cod_CtaCont_Contrapartida").Caption = "ContraPartida"
    gexPlan.Columns("Cod_CtaCont_Contrapartida").Width = "1200"
    gexPlan.Columns("Des_CtaCont_Contrapartida").Width = "2800"
    
Exit Sub
lblError:
    MsgBox err.Description, vbCritical, "Mensaje del Sistema"
Exit Sub
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
    gexPlan.Enabled = False
    fraAdicionar.Visible = True
    OptAlm_Fardos.Value = True
    Fra_Almacen.Visible = False
    CmbTipMov.ListIndex = -1
Case "ELIMINAR"
    If MsgBox("¿Seguro de eliminar el registro seleccionado?", vbQuestion + vbYesNo, "Mensaje del Sistema") = vbNo Then Exit Sub
    If eliminar Then
        Call Buscar
    End If
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    If Adicionar Then
        fraAdicionar.Visible = False
        gexPlan.Enabled = True
        CmbTipMov.ListIndex = -1
        txtCuenta.Text = ""
        txtCuentaDes.Text = ""
        Call Buscar
    End If
Case "CANCELAR"
    fraAdicionar.Visible = False
    gexPlan.Enabled = True
End Select
End Sub



Private Sub OptAlm_Fardos_Click()
    Fra_Almacen.Visible = False
    strSQL = "SELECT Cod_TipMov , Descripcion FROM HI_Tiposmov WHERE tip_item='F' "
    Call LlenaCombo(Me.CmbTipMov, strSQL, cCONNECT)
    Call Buscar
End Sub

Private Sub OptAlm_Varios_Click()
    Fra_Almacen.Visible = True
    TxtCod_Almacen.SetFocus
End Sub

Private Sub TxtCod_Almacen_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Buscar_Almacen 1
    End If
End Sub

Private Sub txtCuenta_GotFocus()
    SelectionText txtCuenta
End Sub

Private Sub txtCuentaDes_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        BUSCA_CUENTACONTABLE_0 3
    End If
End Sub

Private Sub txtCuenta_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 40 Then
      txtDes_Cuenta.SetFocus
End If
End Sub

Private Sub txtCuenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn And txtCuenta <> "" Then
        If RTrim(txtCuenta.Text) = "" Then
            BUSCA_CUENTACONTABLE_0 3
        Else
            BUSCA_CUENTACONTABLE_0 1
        End If
    Else
        If KeyAscii = vbKeyReturn Then
            FunctButt2.SetFocus
        End If
    End If
    
End Sub


Private Sub BUSCA_CUENTACONTABLE_0(Tipo As Integer)
On Error GoTo errx
Dim strSQL  As String

    Select Case Tipo
    Case 1:
        strSQL = "SELECT cod_ctacont as 'Código', des_ctacont as 'Descripción' " & _
                 "FROM CN_PLANCONTABLE WHERE ano= '" & lblAno.Caption & "' and cod_ctacont  like '" & Trim(txtCuenta.Text) & "%' ORDER BY cod_ctacont "
                
    Case 2, 3:
            strSQL = "SELECT cod_ctacont AS 'Código', " & _
            " des_ctacont as 'Descripción' " & _
            "FROM CN_PLANCONTABLE  " & _
            "WHERE ano= '" & lblAno.Caption & "' and DES_CTACONT LIKE '%" & Trim(Me.txtCuentaDes.Text) _
            & "%' AND DATALENGTH(RTRIM(COD_CTACONT )) = 8 ORDER BY 2"
    End Select
    
    With frmBusqGeneral3
        .Caption = "Buscar Cuenta"
        .sQuery = strSQL
        .CARGAR_DATOS
        Set .oParent = Me
        
        .gexLista.Columns("Código").Caption = "Código"
        .gexLista.Columns("Descripción").Caption = "Desc. Cuenta"
        
        .gexLista.Columns("Descripción").Width = 4800
                
        If .gexLista.RowCount > 1 Then
            .Show vbModal
        Else
            Codigo = .gexLista.Value(.gexLista.Columns("Código").Index)
            Descripcion = .gexLista.Value(.gexLista.Columns("Descripción").Index)
        End If
            
        
        If .gexLista.RowCount > 0 And Not .bCancel Then
            txtCuenta = Codigo
            txtCuentaDes = Descripcion
            FunctButt2.SetFocus
            Codigo = "": Descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    
errx:
    errores err.Number
End Sub

Function Adicionar() As Boolean
On Error GoTo lblError

If OptAlm_Fardos.Value = True Then
    strSQL = "EXEC CN_MANT_CUENTAS_ASOCIADAS_COSTOS_CONTRAPARTIDAS_FARDOS 'I','" & lblAno.Caption & "','" & lblCuenta.Caption & "','" & Mid(CmbTipMov.Text, 1, 3) & "','" & txtCuenta.Text & "'"
Else
    strSQL = "EXEC CN_MANT_CUENTAS_ASOCIADAS_COSTOS_CONTRAPARTIDA_HILANDERIA 'I','" & lblAno.Caption & "','" & lblCuenta.Caption & "','" & TxtCod_Almacen.Text & "','" & Mid(CmbTipMov.Text, 1, 3) & "','" & txtCuenta.Text & "','" & TxtGlosa.Text & "'"
End If
    
    ExecuteCommandSQL cCONNECT, strSQL
    Adicionar = True
Exit Function
lblError:
    Adicionar = False
    MsgBox err.Description, vbCritical, "Mensaje del Sistema"
End Function

Function eliminar() As Boolean
On Error GoTo lblError
    
    
    ''''''If OptAlm_Fardos.Value = True Then
    If Trim(gexPlan.Value(gexPlan.Columns("Cod_Almacen").Index)) = "" Then
        strSQL = "EXEC CN_MANT_CUENTAS_ASOCIADAS_COSTOS_CONTRAPARTIDAS_FARDOS 'D','" & lblAno.Caption & "','" & lblCuenta.Caption & "','" & Trim(gexPlan.Value(gexPlan.Columns("Cod_TipMov").Index)) & "','" & Trim(gexPlan.Value(gexPlan.Columns("Cod_CtaCont_Contrapartida").Index)) & "'"
    Else
        strSQL = "EXEC CN_MANT_CUENTAS_ASOCIADAS_COSTOS_CONTRAPARTIDA_HILANDERIA 'D','" & lblAno.Caption & "','" & lblCuenta.Caption & "','" & Trim(gexPlan.Value(gexPlan.Columns("Cod_Almacen").Index)) & "','" & Trim(gexPlan.Value(gexPlan.Columns("Cod_TipMov").Index)) & "','" & Trim(gexPlan.Value(gexPlan.Columns("Cod_CtaCont_Contrapartida").Index)) & "'"
    End If

    ExecuteCommandSQL cCONNECT, strSQL
    eliminar = True
Exit Function
lblError:
    eliminar = False
    MsgBox err.Description, vbCritical, "Mensaje del Sistema"
End Function




Private Sub Buscar_Almacen(Opcion As Integer)
On Error GoTo Fin
Dim rstAux As ADODB.Recordset, strSQL As String
    
    Select Case Opcion
        Case 1: strSQL = "SELECT Cod_Almacen,Nom_Almacen from Hi_Almacen where Cod_Almacen like '%" & TxtCod_Almacen.Text & "%'"
        Case 2: strSQL = "SELECT Cod_Almacen,Nom_Almacen from Hi_Almacen where Nom_Almacen like '%" & TxtNom_Almacen.Text & "%'"
    End Select
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .CARGAR_DATOS
        
        Me.Codigo = ""
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then
          .Show vbModal
        ElseIf rstAux.RecordCount = 1 Then
            Codigo = Trim(rstAux!Cod_Almacen)
            Descripcion = Trim(rstAux!Nom_Almacen)
        Else
        
          Me.Codigo = ".."
        End If
        
        If Me.Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCod_Almacen.Text = Trim(Codigo)
            TxtNom_Almacen.Text = Trim(Descripcion)
            strSQL = "SELECT B.Cod_TipMov , Descripcion FROM HI_TIPMOVIALM A , HI_Tiposmov B WHERE Cod_Almacen = '" & TxtCod_Almacen.Text & "' AND A.Cod_TipMov = B.Cod_TipMov"
            Call LlenaCombo(Me.CmbTipMov, strSQL, cCONNECT)
            
            Select Case Opcion
                Case 1: SendKeys "{TAB}": SendKeys "{TAB}"
                Case 2: SendKeys "{TAB}"
            End Select
        Else
            SendKeys "{TAB}"
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Resume
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly
End Sub

Private Sub TxtNom_Almacen_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Buscar_Almacen 2
    End If
End Sub
