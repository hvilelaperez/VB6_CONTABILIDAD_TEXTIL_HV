VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form Frm030200SaldoCuenta10 
   Caption         =   "3.2 LIBRO DE INVENTARIOS Y BALANCES - DETALLE DEL SALDO DE LA CUENTA 10 EFECTIVO Y EQUIVALENTES DE EFECTIVO (PCGE) "
   ClientHeight    =   8160
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   12885
   LinkTopic       =   "Form1"
   ScaleHeight     =   8160
   ScaleWidth      =   12885
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "Imprimir"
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
      Left            =   4245
      TabIndex        =   28
      Top             =   7440
      Width           =   1485
   End
   Begin VB.Frame Frame1 
      Height          =   2565
      Left            =   30
      TabIndex        =   2
      Top             =   0
      Width           =   12795
      Begin VB.CommandButton CmdCargar 
         Caption         =   "Cargar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   6735
         TabIndex        =   27
         Top             =   285
         Width           =   1770
      End
      Begin VB.ComboBox CboTipoMoneda 
         Height          =   315
         Left            =   2790
         Style           =   2  'Dropdown List
         TabIndex        =   18
         Top             =   2115
         Width           =   8925
      End
      Begin VB.TextBox TxtNumEntiFinanciera 
         Alignment       =   1  'Right Justify
         Height          =   345
         Left            =   2790
         MaxLength       =   30
         TabIndex        =   16
         Top             =   1635
         Width           =   2670
      End
      Begin VB.TextBox TxtCodCtaContaDesa 
         Height          =   315
         Left            =   2790
         MaxLength       =   24
         TabIndex        =   15
         Top             =   720
         Width           =   2535
      End
      Begin VB.ComboBox CboCODEF 
         Height          =   315
         Left            =   2790
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   1245
         Width           =   8955
      End
      Begin VB.ComboBox CboAno 
         Height          =   315
         Left            =   2790
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   270
         Width           =   1140
      End
      Begin VB.ComboBox CboMes 
         Height          =   315
         Left            =   4605
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   270
         Width           =   1620
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 4"
         Height          =   195
         Left            =   11130
         TabIndex        =   20
         Top             =   1920
         Width           =   540
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Moneda :"
         Height          =   195
         Left            =   1455
         TabIndex        =   19
         Top             =   2145
         Width           =   1260
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Número de la Entidad Financiera :"
         Height          =   195
         Left            =   315
         TabIndex        =   17
         Top             =   1695
         Width           =   2400
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Año :"
         Height          =   195
         Left            =   2340
         TabIndex        =   9
         Top             =   360
         Width           =   375
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cod. Cta Contable Desagregada :"
         Height          =   195
         Left            =   330
         TabIndex        =   8
         Top             =   750
         Width           =   2385
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cod. Entidad Financiera :"
         Height          =   195
         Left            =   930
         TabIndex        =   7
         Top             =   1305
         Width           =   1785
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mes :"
         Height          =   195
         Left            =   4170
         TabIndex        =   6
         Top             =   360
         Width           =   390
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 3"
         Height          =   195
         Left            =   11025
         TabIndex        =   5
         Top             =   1065
         Width           =   540
      End
   End
   Begin VB.Frame Frame2 
      Height          =   1485
      Left            =   30
      TabIndex        =   1
      Top             =   2460
      Width           =   12795
      Begin VB.ComboBox CboEOp 
         Height          =   315
         Left            =   2760
         Style           =   2  'Dropdown List
         TabIndex        =   25
         Top             =   1005
         Width           =   8985
      End
      Begin VB.TextBox TxtSaldoAcreedor 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2760
         TabIndex        =   24
         Top             =   615
         Width           =   2400
      End
      Begin VB.TextBox TxtSaldoDeudor 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2760
         TabIndex        =   22
         Top             =   255
         Width           =   2400
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Estado Operacion :"
         Height          =   195
         Left            =   1320
         TabIndex        =   26
         Top             =   1065
         Width           =   1365
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Saldo Acreedor:"
         Height          =   195
         Left            =   1545
         TabIndex        =   23
         Top             =   660
         Width           =   1140
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Saldo Deudor :"
         Height          =   195
         Left            =   1620
         TabIndex        =   21
         Top             =   300
         Width           =   1065
      End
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
      Left            =   1140
      TabIndex        =   14
      Top             =   7440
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
      Left            =   2640
      TabIndex        =   13
      Top             =   7440
      Width           =   1485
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
      Left            =   7065
      TabIndex        =   12
      Top             =   7440
      Width           =   1485
   End
   Begin GridEX20.GridEX DatosDetalle 
      Height          =   3825
      Left            =   120
      TabIndex        =   10
      Top             =   3450
      Width           =   12585
      _ExtentX        =   22199
      _ExtentY        =   6747
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmSaldoCuenta10.frx":0000
      Column(2)       =   "FrmSaldoCuenta10.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmSaldoCuenta10.frx":016C
      FormatStyle(2)  =   "FrmSaldoCuenta10.frx":02A4
      FormatStyle(3)  =   "FrmSaldoCuenta10.frx":0354
      FormatStyle(4)  =   "FrmSaldoCuenta10.frx":0408
      FormatStyle(5)  =   "FrmSaldoCuenta10.frx":04E0
      FormatStyle(6)  =   "FrmSaldoCuenta10.frx":0598
      ImageCount      =   0
      PrinterProperties=   "FrmSaldoCuenta10.frx":0678
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00404040&
      Height          =   4095
      Left            =   15
      TabIndex        =   11
      Top             =   3300
      Width           =   12810
   End
End
Attribute VB_Name = "Frm030200SaldoCuenta10"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CboAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    CboMes.SetFocus
End If
End Sub

Private Sub CboCODEF_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    TxtNumEntiFinanciera.SelStart = 0
    TxtNumEntiFinanciera.SelLength = Len(TxtNumEntiFinanciera.Text)
    TxtNumEntiFinanciera.SetFocus
End If
End Sub

Private Sub CboEOp_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        CmdGrabar.SetFocus
    End If
End Sub

Private Sub CboMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    TxtCodCtaContaDesa.SelStart = 0
    TxtCodCtaContaDesa.SelLength = Len(TxtCodCtaContaDesa.Text)
    TxtCodCtaContaDesa.SetFocus
End If
End Sub

Private Sub CboTipoMoneda_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
    TxtSaldoDeudor.SelStart = 0
    TxtSaldoDeudor.SelLength = Len(TxtSaldoDeudor.Text)
    TxtSaldoDeudor.SetFocus
 End If
End Sub

Private Sub CmdCargar_Click()
Set Formulario = Forms.Add("Frm030200SaldoCuenta10") 'Trim(Me.Name)
Consulta = "SELECT Cod_CtaCont From CN_PLE_030200 WHERE Ano = "
eProcedimiento = "procCN_PLE_032000_Cargar"
FrmCargaInfoLibro2.CboAno.ListIndex = CboAno.ListIndex
FrmCargaInfoLibro2.CboMes.ListIndex = CboMes.ListIndex
FrmCargaInfoLibro2.CboMesF.ListIndex = 11
FrmCargaInfoLibro2.Show 1
Unload Me
End Sub

Private Sub CmdEliminar_Click()
'VALIDANDO QUE ESTEN LLENOS LOS CAMPOS
If Trim(TxtCodCtaContaDesa.Text) = "" Then
    MsgBox "No Existe Información en Cta. Contable Desagregada" & vbLf & "Seleccione un Elemento de la Grilla...", vbInformation, Me.Caption
    DatosDetalle.SetFocus
    Exit Sub
End If
If Trim(TxtNumEntiFinanciera.Text) = "" Then
    MsgBox "No Existe Información de Número de Entidad Financiera" & vbLf & "Seleccione un Elemento de la Grilla...", vbInformation, Me.Caption
    DatosDetalle.SetFocus
    Exit Sub
End If
If Trim(TxtSaldoDeudor.Text) = "" Then
    MsgBox "No Ingreso Información del Saldo Deudor " & vbLf & "Seleccione un Elemento de la Grilla...", vbInformation, Me.Caption
    DatosDetalle.SetFocus
    Exit Sub
End If
If Trim(TxtSaldoAcreedor.Text) = "" Then
    MsgBox "No Ingreso Información del Saldo Acreedor" & vbLf & "Seleccione un Elemento de la Grilla...", vbInformation, Me.Caption
    DatosDetalle.SetFocus
    Exit Sub
End If

    If MsgBox("Esta Seguro de Eliminar el Registro ?", vbQuestion + vbYesNo, "Eliminar") = vbYes Then
        Call EliminarRegistro
    End If

End Sub

Private Sub CmdGrabar_Click()
If Len(Trim(TxtCodCtaContaDesa.Text)) < 3 Then
    MsgBox "Codigo de Cta debe tener igual o mayor a 3 digitos", vbCritical, Me.Caption
    TxtCodCtaContaDesa.SelStart = 0
    TxtCodCtaContaDesa.SelLength = Len(TxtCodCtaContaDesa)
    If TxtCodCtaContaDesa.Enabled = True Then TxtCodCtaContaDesa.SetFocus
    Exit Sub
End If

'VALIDANDO QUE ESTEN LLENOS LOS CAMPOS
If Trim(TxtNumEntiFinanciera.Text) = "" Then
    MsgBox "No Existe Información en Número Entidad Financiera " & vbLf & "Ingrese Información ...", vbInformation, Me.Caption
    TxtNumEntiFinanciera.SetFocus
    Exit Sub
End If
If Trim(TxtSaldoDeudor.Text) = "" Then
    MsgBox "No Existe Información en Saldo de Deudor ...." & vbLf & "Seleccione un Elemento...", vbInformation, Me.Caption
    CboREF.SetFocus
    Exit Sub
End If
If Trim(TxtSaldoAcreedor.Text) = "" Then
    MsgBox "No Ingreso Información del Saldo Rubro Estado Contable .." & vbLf & "Seleccione un Elemento...", vbInformation, Me.Caption
    TxtSaldoAcreedor.SetFocus
    Exit Sub
End If
    If MsgBox("Esta Seguro de Grabar la Información ?", vbQuestion + vbYesNo, "Grabar") = vbYes Then
        Call GuardarDatos
    End If


End Sub

Private Sub CmdImprimir_Click()
Dim Ano As String
Dim MES As String

Ano = CboAno.Text
MES = Format(CboMes.ListIndex + 1, "00")

Call Exportar_Excel("procCN_PLE_030200_Consultar", Ano, MES, Me.Caption)
End Sub

Private Sub CmdSalir_Click()
Unload Me
End Sub

Private Sub DatosDetalle_Click()
Mostrar_Datos_Grilla
End Sub

Private Sub Form_Activate()
If eNewReg = False Then
    Frame1.Enabled = False
    Frame1.BackColor = &H808080
    DatosDetalle.Enabled = True
    TxtSaldoDeudor.SetFocus
Else
    DatosDetalle.Enabled = False
    Frame1.BackColor = &H8000000F
End If
End Sub

Private Sub Form_Load()
Call Anno(CboAno)
Call Mes_Anno(CboMes)
If eIndiceMes >= 0 Then CboMes.ListIndex = eIndiceMes
If Trim(eAno) <> "" Then CboAno.Text = eAno

Call Carga_EstadoOPeracion(CboEOp)
'Call Carga_TblaCon2Campos(CboCODEF, "CN_Ple_EntidadFinanciera", "CodEntidadF", "Descripcion")
Call Carga_TblaCon2Campos(CboCODEF, "TG_Banco", "Cod_Banco_SUNAT", "Nom_Banco")
'Call Carga_TblaCon2Campos(CboTipoMoneda, "CN_Ple_TipoMoneda", "CodMoneda", "Descripcion")
Call Carga_TblaCon2Campos(CboTipoMoneda, "TG_Moneda", "Cod_Moneda_Sunat", "Nom_Moneda")

Call CargarDatos
Call Entorno
End Sub

Private Sub TxtCodCtaContaDesa_KeyPress(KeyAscii As Integer)
    KeyAscii = Formato_Moneda(KeyAscii)
    
    If KeyAscii = 13 Then
        If Trim(TxtCodCtaContaDesa.Text) <> "" Then
            If Len(Trim(TxtCodCtaContaDesa.Text)) < 3 Then
                MsgBox "La cuenta tiene que ser de 3 digitos a más", vbCritical, Me.Caption
                TxtCodCtaContaDesa.SelStart = 0
                TxtCodCtaContaDesa.SelLength = Len(TxtCodCtaContaDesa.Text)
                TxtCodCtaContaDesa.SetFocus
                Exit Sub
            End If
            CboCODEF.SetFocus
        Else
            MsgBox "Ingrese Codigo de Cuenta Contable, Por Favor ....", vbCritical, Me.Caption
            TxtCodCtaContaDesa.SelStart = 0
            TxtCodCtaContaDesa.SelLength = Len(TxtCodCtaContaDesa.Text)
            TxtCodCtaContaDesa.SetFocus
            Exit Sub
        End If
    End If
End Sub

Private Sub TxtNumEntiFinanciera_KeyPress(KeyAscii As Integer)

    
    If KeyAscii = 13 Then
        If Trim(TxtCodCtaContaDesa.Text) <> "" Then
            CboTipoMoneda.SetFocus
        Else
            MsgBox "Ingrese Número de Entidad Financiera, Por Favor ....", vbCritical, Me.Caption
            TxtCodCtaContaDesa.SelStart = 0
            TxtCodCtaContaDesa.SelLength = Len(TxtCodCtaContaDesa.Text)
            TxtCodCtaContaDesa.SetFocus
            Exit Sub
        End If
    End If
End Sub



Private Sub TxtSaldoAcreedor_KeyPress(KeyAscii As Integer)
    KeyAscii = Formato_Moneda(KeyAscii)
    
    If KeyAscii = 13 Then
        TxtSaldoAcreedor.Text = Format(TxtSaldoAcreedor.Text, "###,###.#0")
        If Trim(TxtSaldoDeudor.Text) <> "" Then
            CboEOp.SetFocus
        Else
            MsgBox "Ingrese Saldo de Acreedor ..., Por Favor ....", vbCritical, Me.Caption
            TxtSaldoAcreedor.SelStart = 0
            TxtSaldoAcreedor.SelLength = Len(TxtSaldoAcreedor.Text)
            TxtSaldoAcreedor.SetFocus
            Exit Sub
        End If
    End If
End Sub

Private Sub TxtSaldoDeudor_KeyPress(KeyAscii As Integer)

    KeyAscii = Formato_Moneda(KeyAscii)
    
    If KeyAscii = 13 Then
        TxtSaldoDeudor.Text = Format(TxtSaldoDeudor.Text, "###,###.#0")
        If Trim(TxtSaldoDeudor.Text) <> "" Then
            TxtSaldoAcreedor.SetFocus
        Else
            MsgBox "Ingrese Saldo de Deudor ..., Por Favor ....", vbCritical, Me.Caption
            TxtSaldoDeudor.SelStart = 0
            TxtSaldoDeudor.SelLength = Len(TxtSaldoDeudor.Text)
            TxtSaldoDeudor.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Function GuardarDatos() As Boolean
    On Error GoTo SALTO_ERROR
    Dim CtaDes As String
    Dim codEF As String
    Dim NumEF As String
    Dim TipoMoneda As String
    Dim SaldoDeudor As Double
    Dim SaldoAcreedor As Double
    Dim EstadoOP As String
    
    CtaDes = Trim(TxtCodCtaContaDesa.Text)
    codEF = Left(CboCODEF.Text, InStr(CboCODEF.Text, " ") - 1)
    NumEF = TxtNumEntiFinanciera.Text
    TipoMoneda = Left(CboTipoMoneda.Text, InStr(CboTipoMoneda.Text, " ") - 1)
    SaldoDeudor = CDbl(TxtSaldoDeudor.Text)
    SaldoAcreedor = CDbl(TxtSaldoAcreedor.Text)
    EstadoOP = Left(CboEOp.Text, InStr(CboEOp.Text, " ") - 1)
        
    strSQL = "EXEC procCN_PLE_030200_Grabar '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "', '" & CtaDes & "','" & codEF & "','" & NumEF & "','" & TipoMoneda & "','" & SaldoDeudor & "','" & SaldoAcreedor & "','" & EstadoOP & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    GuardarDatos = True
    
    CargarDatos
    Entorno
    Limpiar

    If CboAno.Enabled = True Then CboAno.SetFocus
    Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    GuardarDatos = False
End Function

Private Sub CargarDatos()
    On Error GoTo SALTO_ERROR
    Dim sSQL As String
    Dim oGroup As GridEX20.JSGroup
    Dim oFormat As JSFormatStyle
    
    Dim CtaDesa As String
    Dim codEF As String
    Dim NumEF As String
    Dim TipMoneda As String
    
    '°sSQL = "procCN_PLE_030200_Consultar '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "','" & CtaDesa & "','" & codEF & "','" & NumEF & "','" & TipMoneda & "','" & eTRegistro & "'"
    sSQL = "procCN_PLE_030200_Consultar '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "'"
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
            
            .Columns("Cod_CtaCont").Width = 1200
            .Columns("Cod_CtaCont").Caption = "Cta. Contable"
            
            .Columns("Cod_Enti_Financiera").Width = 500
            .Columns("Cod_Enti_Financiera").Caption = "Entidad F."
            .Columns("DescriEntiFinanciera").Width = 1900
            .Columns("DescriEntiFinanciera").Caption = "Entidad Fi"
            
           .Columns("Num_Cta_Enti_Financiera").Width = 1000
           .Columns("Num_Cta_Enti_Financiera").Caption = "N° Cta."
           
           .Columns("Tip_Moneda_Cta").Width = 500
           .Columns("Tip_Moneda_Cta").Caption = "Tipo"
           .Columns("DescriMoneda").Width = 1500
           .Columns("DescriMoneda").Caption = "Moneda"
                       
           .Columns("Saldo_Deudor").Width = 1000
           .Columns("Saldo_Deudor").Caption = "Saldo Deudor"
           .Columns("Saldo_Deudor").TextAlignment = jgexAlignRight
           
           .Columns("Saldo_Acreedor").Width = 1000
           .Columns("Saldo_Acreedor").Caption = "Saldo Acreedor"
           .Columns("Saldo_Acreedor").TextAlignment = jgexAlignRight
            
           .Columns("Est_Operacion").Width = 500
           .Columns("Est_Operacion").Caption = "EO"
           .Columns("DescriEO").Width = 2000
           .Columns("DescriEO").Caption = "Estado Operación"
    End With
End Sub


Public Sub Mostrar_Datos_Grilla()
 With DatosDetalle
            TxtCodCtaContaDesa.Text = .Value(.Columns("Cod_CtaCont").Index)
            Call Buscar_Dato_Combo(2, CboCODEF, .Value(.Columns("Cod_Enti_Financiera").Index))
            TxtNumEntiFinanciera.Text = .Value(.Columns("Num_Cta_Enti_Financiera").Index)
            Call Buscar_Dato_Combo(3, CboTipoMoneda, .Value(.Columns("Tip_Moneda_Cta").Index))
            TxtSaldoDeudor.Text = Format(.Value(.Columns("Saldo_Deudor").Index), "###,###.#0")
            TxtSaldoAcreedor.Text = Format(.Value(.Columns("Saldo_Acreedor").Index), "###,###.#0")
            Call Buscar_Dato_Combo(1, CboEOp, .Value(.Columns("Est_Operacion").Index))
 End With
End Sub

Private Function EliminarRegistro() As Boolean
    On Error GoTo SALTO_ERROR
    
    
    Dim CtaDes As String
    Dim codEF As String
    Dim NumEF As String
    Dim TipoMoneda As String
    
    CtaDes = Trim(TxtCodCtaContaDesa.Text)
    codEF = Left(CboCODEF.Text, InStr(CboCODEF.Text, " ") - 1)
    NumEF = TxtNumEntiFinanciera.Text
    TipoMoneda = Left(CboTipoMoneda.Text, InStr(CboTipoMoneda.Text, " ") - 1)
    
    
    strSQL = "EXEC procCN_PLE_030200_ELIMINAR '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "', '" & CtaDes & "','" & codEF & "','" & NumEF & "','" & TipoMoneda & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    EliminarRegistro = True
    
    CargarDatos
    Entorno
    Limpiar
      Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    EliminarRegistro = False
End Function

Public Sub Limpiar()
    TxtCodCtaContaDesa.Text = ""
    TxtNumEntiFinanciera.Text = ""
    TxtSaldoAcreedor.Text = ""
    TxtSaldoDeudor.Text = ""
End Sub
