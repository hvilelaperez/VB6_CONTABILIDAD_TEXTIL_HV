VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form Frm030100RegEstadoSituacionFinanciera 
   Caption         =   "3.1 LIBRO DE INVENTARIOS Y BALANCES - ESTADO DE SITUACIÓN FINANCIERA"
   ClientHeight    =   7260
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   12705
   LinkTopic       =   "Form1"
   ScaleHeight     =   7260
   ScaleWidth      =   12705
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1830
      Left            =   75
      TabIndex        =   1
      Top             =   0
      Width           =   12540
      Begin VB.ComboBox CboMes 
         Height          =   315
         Left            =   4605
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   270
         Width           =   1620
      End
      Begin VB.ComboBox CboAno 
         Height          =   315
         Left            =   2790
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   270
         Width           =   1140
      End
      Begin VB.ComboBox CboREF 
         Height          =   315
         Left            =   2790
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   1245
         Width           =   9090
      End
      Begin VB.ComboBox CboCatalogo 
         Height          =   315
         Left            =   2790
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   690
         Width           =   9075
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 34"
         Height          =   195
         Left            =   11130
         TabIndex        =   17
         Top             =   1065
         Width           =   765
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 22"
         Height          =   195
         Left            =   11130
         TabIndex        =   16
         Top             =   510
         Width           =   765
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mes :"
         Height          =   195
         Left            =   4170
         TabIndex        =   12
         Top             =   360
         Width           =   390
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Codigo Rubro Estado Financiero :"
         Height          =   195
         Left            =   375
         TabIndex        =   4
         Top             =   1260
         Width           =   2385
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Codigo Catalogo :"
         Height          =   195
         Left            =   1470
         TabIndex        =   3
         Top             =   750
         Width           =   1260
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Año :"
         Height          =   195
         Left            =   2340
         TabIndex        =   2
         Top             =   360
         Width           =   375
      End
   End
   Begin VB.Frame Frame2 
      Height          =   1080
      Left            =   75
      TabIndex        =   7
      Top             =   1725
      Width           =   12540
      Begin VB.ComboBox CboEOp 
         Height          =   315
         Left            =   2760
         Style           =   2  'Dropdown List
         TabIndex        =   18
         Top             =   600
         Width           =   9120
      End
      Begin VB.TextBox TxtSaldoRC 
         Alignment       =   1  'Right Justify
         Height          =   345
         Left            =   2760
         TabIndex        =   11
         Top             =   240
         Width           =   1590
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Estado Operacion :"
         Height          =   195
         Left            =   1365
         TabIndex        =   9
         Top             =   660
         Width           =   1365
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Saldo Rubro Contable :"
         Height          =   195
         Left            =   1080
         TabIndex        =   8
         Top             =   315
         Width           =   1650
      End
   End
   Begin GridEX20.GridEX DatosDetalle 
      Height          =   3870
      Left            =   150
      TabIndex        =   19
      Top             =   2340
      Width           =   12345
      _ExtentX        =   21775
      _ExtentY        =   6826
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmRegEstadoSituacionFinanciera.frx":0000
      Column(2)       =   "FrmRegEstadoSituacionFinanciera.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmRegEstadoSituacionFinanciera.frx":016C
      FormatStyle(2)  =   "FrmRegEstadoSituacionFinanciera.frx":02A4
      FormatStyle(3)  =   "FrmRegEstadoSituacionFinanciera.frx":0354
      FormatStyle(4)  =   "FrmRegEstadoSituacionFinanciera.frx":0408
      FormatStyle(5)  =   "FrmRegEstadoSituacionFinanciera.frx":04E0
      FormatStyle(6)  =   "FrmRegEstadoSituacionFinanciera.frx":0598
      ImageCount      =   0
      PrinterProperties=   "FrmRegEstadoSituacionFinanciera.frx":0678
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00404040&
      Height          =   3990
      Left            =   75
      TabIndex        =   20
      Top             =   2475
      Width           =   12540
   End
   Begin VB.CommandButton CmdSalir 
      Caption         =   "Salir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   7230
      TabIndex        =   15
      Top             =   6525
      Width           =   1485
   End
   Begin VB.CommandButton CmdEliminar 
      Caption         =   "Eliminar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   2880
      TabIndex        =   14
      Top             =   6525
      Width           =   1485
   End
   Begin VB.CommandButton CmdGrabar 
      Caption         =   "Grabar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   1305
      TabIndex        =   10
      Top             =   6525
      Width           =   1485
   End
End
Attribute VB_Name = "Frm030100RegEstadoSituacionFinanciera"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strSQL As String
Dim Codigo As String

Private Sub CboAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        CboMes.SetFocus
    End If
End Sub

Private Sub CboCatalogo_Change()
Call Cargar_Combos_SF2
End Sub

Private Sub CboCatalogo_Click()
Call Cargar_Combos_SF2
End Sub

Private Sub CboCatalogo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    CboREF.SetFocus
End If
End Sub

Private Sub CboEOp_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If CmdGrabar.Visible = True Then CmdGrabar.SetFocus
End If
End Sub

Private Sub CboMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    CboCatalogo.SetFocus
End If
End Sub

Private Sub CboREF_Change()
TxtSaldoRC.SelStart = 0
TxtSaldoRC.SelLength = Len(TxtSaldoRC.Text)
TxtSaldoRC.SetFocus
End Sub

Private Sub CboREF_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    TxtSaldoRC.SetFocus
End If

End Sub

Private Sub CmdEliminar_Click()
'VALIDANDO QUE ESTEN LLENOS LOS CAMPOS
If Trim(CboCatalogo.Text) = "" Then
    MsgBox "No Existe Información en Catalogo ...." & vbLf & "Seleccione un Elemento de la Grilla...", vbInformation, Me.Caption
    DatosDetalle.SetFocus
    Exit Sub
End If
If Trim(CboREF.Text) = "" Then
    MsgBox "No Existe Información de Rubro Estado Financiero ...." & vbLf & "Seleccione un Elemento de la Grilla...", vbInformation, Me.Caption
    DatosDetalle.SetFocus
    Exit Sub
End If
If Trim(TxtSaldoRC.Text) = "" Then
    MsgBox "No Ingreso Información del Saldo Rubro Estado Contable .." & vbLf & "Seleccione un Elemento de la Grilla...", vbInformation, Me.Caption
    DatosDetalle.SetFocus
    Exit Sub
End If
    If MsgBox("Esta Seguro de Eliminar el Registro ?", vbQuestion + vbYesNo, Me.Caption) = vbYes Then
        Call EliminarRegistro
    End If

End Sub

Private Sub CmdGrabar_Click()
'VALIDANDO QUE ESTEN LLENOS LOS CAMPOS
If Trim(CboCatalogo.Text) = "" Then
    MsgBox "No Existe Información en Catalogo ...." & vbLf & "Seleccione un Elemento...", vbInformation, Me.Caption
    CboCatalogo.SetFocus
    Exit Sub
End If
If Trim(CboREF.Text) = "" Then
    MsgBox "No Existe Información de Rubro Estado Financiero ...." & vbLf & "Seleccione un Elemento...", vbInformation, Me.Caption
    CboREF.SetFocus
    Exit Sub
End If
If Trim(TxtSaldoRC.Text) = "" Then
    MsgBox "No Ingreso Información del Saldo Rubro Estado Contable .." & vbLf & "Seleccione un Elemento...", vbInformation, Me.Caption
    TxtSaldoRC.SetFocus
    Exit Sub
End If
    If MsgBox("Esta Seguro de Grabar la Información ?", vbQuestion + vbYesNo, Me.Caption) = vbYes Then
        Call GuardarDatos
    End If
End Sub

Private Sub CmdSalir_Click()
Unload Me
End Sub

Public Sub Cargar_Combos_SF1()
'°°° Cargando Catalogo
strSQL = "SELECT CodCatEF , Descripcion FROM CN_Ple_CatalogoEF ORDER BY CodCatEF"
Call LlenaCombo(Me.CboCatalogo, strSQL, cCONNECT)
Me.CboCatalogo.ListIndex = 0
End Sub
Public Sub Cargar_Combos_SF2()
    Codigo = Left(Trim(CboCatalogo.Text), 2)
    '°°° Cargando Codigo Rubro Estado Financiero
    '°°° strSQL = "SELECT CodRubrosEF, Descripcion, CodRegistro, CodEF FROM CN_Ple_RubrosEF WHERE CodRegistro ='" & eTipoRegistro & "' AND CodEF='01'"
    strSQL = "SELECT CodRubrosEF, Descripcion FROM CN_Ple_RubrosEF WHERE CodRegistro ='" & eTRegistro & "' AND CodEF='" & Codigo & "'"
    Call LlenaCombo(Me.CboREF, strSQL, cCONNECT)
    
    If Me.CboREF.ListCount > 0 Then
        Me.CboREF.ListIndex = 0
    End If
    
    If Codigo = "09" Then
        CboREF.Clear
        CboREF.AddItem CboCatalogo.Text
        CboREF.ListIndex = 0
    End If
End Sub

Private Sub DatosDetalle_Click()
Mostrar_Datos_Grilla
End Sub

Private Sub Form_Activate()
If eNewReg = False Then
    Frame1.Enabled = False
    Frame1.BackColor = &H808080
    DatosDetalle.Enabled = True
    TxtSaldoRC.SetFocus
Else
    Frame1.BackColor = &H8000000F
    DatosDetalle.Enabled = False
End If
End Sub

Private Sub Form_Load()
Call Anno(CboAno)
Call Mes_Anno(CboMes)
If eIndiceMes >= 0 Then CboMes.ListIndex = eIndiceMes

Call Carga_EstadoOPeracion(CboEOp)
Call Cargar_Combos_SF1

Call cargarDatos
Call Entorno

End Sub

Private Sub TxtSaldoRC_KeyPress(KeyAscii As Integer)

    KeyAscii = Formato_Moneda(KeyAscii)
    
    If KeyAscii = 13 Then
        If Trim(TxtSaldoRC.Text) <> "" Then
            TxtSaldoRC.Text = Format(TxtSaldoRC.Text, "###,###.#0")
            CboEOp.SetFocus
        Else
            MsgBox "Ingrese Saldo de Rubro Contable, Por Favor ....", vbInformation, Me.Caption
            Exit Sub
        End If
    End If

End Sub
Private Function GuardarDatos() As Boolean
    On Error GoTo SALTO_ERROR
    strSQL = "EXEC procCN_PLE_030100_GRABAR '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "', '" & Left(CboCatalogo, 2) & "','" & Left(CboREF, 6) & "','" & CDbl(TxtSaldoRC) & "','" & Left(CboEOp, 1) & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    GuardarDatos = True
    
'''''    Dim iPos As Integer
'''''    iPos = gexPlan.Row
    cargarDatos
    
    Entorno
'''''    Select Case sACCION
'''''        Case "I"
'''''            gexPlan.Row = 0: gexPlan.SetFocus
'''''        Case "U"
'''''            gexPlan.Row = iPos: gexPlan.SetFocus
'''''        Case "D"
'''''            If gexPlan.RowCount > 0 Then
'''''                gexPlan.Row = 0: gexPlan.SetFocus
'''''            End If
'''''    End Select
    TxtSaldoRC.Text = ""
    If CboAno.Enabled = True Then CboAno.SetFocus
    Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    GuardarDatos = False
End Function
Private Function EliminarRegistro() As Boolean
    On Error GoTo SALTO_ERROR
    strSQL = "EXEC procCN_PLE_030100_ELIMINAR '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "', '" & Left(CboCatalogo, 2) & "','" & Left(CboREF, 6) & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    EliminarRegistro = True
    
    cargarDatos
    Entorno
    TxtSaldoRC.Text = ""
      Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    EliminarRegistro = False
End Function

Private Sub cargarDatos()
    On Error GoTo SALTO_ERROR
    Dim sSQL As String
    Dim oGroup As GridEX20.JSGroup
    Dim oFormat As JSFormatStyle
    
    sSQL = "procCN_PLE_030100_Consultar '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "','" & Left(CboCatalogo, 2) & "','" & eTRegistro & "'"
    
        Set DatosDetalle.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)
    
    Exit Sub
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub

Public Sub Entorno()
    With DatosDetalle
            .Columns("Ano").Width = 500
            .Columns("Ano").Caption = "Ano"
            
            .Columns("Mes").Width = 500
            .Columns("Mes").Caption = "Mes"
            
            .Columns("Cod_Catalogo").Width = 800
            .Columns("Cod_Catalogo").Caption = "Catalogo"
            .Columns("DescriCat").Width = 2500
            .Columns("DescriCat").Caption = "Descri. Catalogo"
            
            .Columns("Cod_Est_Finan").Width = 1000
            .Columns("Cod_Est_Finan").Caption = "Est.Financiero"
            .Columns("DescriEF").Width = 2500
            .Columns("DescriEF").Caption = "Estado Financiero"
            
            .Columns("Sal_CtaCont").Width = 1500
            .Columns("Sal_CtaCont").Caption = "Saldo Cta Corriente"
            .Columns("Sal_CtaCont").TextAlignment = jgexAlignRight
            
            .Columns("Est_Operacion").Width = 500
            .Columns("Est_Operacion").Caption = "EO"
            .Columns("DescriEO").Width = 2500
            .Columns("DescriEO").Caption = "Estado Operación"
            
            '.Columns("Imp_Total").Visible = False
    End With
End Sub

Public Sub Mostrar_Datos_Grilla()
 With DatosDetalle
            Call Buscar_Dato_Combo(2, CboCatalogo, .Value(.Columns("Cod_Catalogo").Index))
            Call Buscar_Dato_Combo(6, CboREF, .Value(.Columns("Cod_Est_Finan").Index))
            TxtSaldoRC.Text = Format(.Value(.Columns("Sal_CtaCont").Index), "###,###.#0")
            Call Buscar_Dato_Combo(1, CboEOp, .Value(.Columns("Est_Operacion").Index))
 End With
End Sub

