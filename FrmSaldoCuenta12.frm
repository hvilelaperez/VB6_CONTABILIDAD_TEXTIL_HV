VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "NumBox.ocx"
Begin VB.Form Frm030300SaldoCuenta12 
   Caption         =   "3.3 LIBRO DE INVENTARIOS Y BALANCES - DETALLE DEL SALDO DE LA CUENTA 12 CUENTAS POR COBRAR COMERCIALES – TERCEROS"
   ClientHeight    =   8340
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   13365
   LinkTopic       =   "Form1"
   ScaleHeight     =   8340
   ScaleWidth      =   13365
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
      Left            =   4530
      TabIndex        =   29
      Top             =   7635
      Width           =   1485
   End
   Begin VB.Frame Frame1 
      Height          =   2655
      Left            =   120
      TabIndex        =   1
      Top             =   15
      Width           =   13125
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
         Height          =   600
         Left            =   7140
         TabIndex        =   28
         Top             =   225
         Width           =   1785
      End
      Begin VB.TextBox TxtCUO 
         Height          =   345
         Left            =   2910
         MaxLength       =   40
         TabIndex        =   26
         Top             =   915
         Width           =   2670
      End
      Begin VB.TextBox TxtNumDocIdentidad 
         Height          =   345
         Left            =   9585
         MaxLength       =   15
         TabIndex        =   23
         Top             =   1890
         Width           =   1995
      End
      Begin VB.ComboBox CboMes 
         Height          =   315
         Left            =   5115
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   270
         Width           =   1620
      End
      Begin VB.ComboBox CboAno 
         Height          =   315
         Left            =   3315
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   270
         Width           =   1140
      End
      Begin VB.TextBox TxtNumCorre 
         Height          =   345
         Left            =   2925
         MaxLength       =   9
         TabIndex        =   3
         Top             =   1410
         Width           =   1875
      End
      Begin VB.ComboBox CboTipoDocIdentidad 
         Height          =   315
         Left            =   2925
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   1920
         Width           =   4590
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Num.  Doc. Identidad :"
         Height          =   195
         Left            =   7935
         TabIndex        =   22
         Top             =   1965
         Width           =   1605
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mes :"
         Height          =   195
         Left            =   4680
         TabIndex        =   10
         Top             =   330
         Width           =   390
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cod. Unico de Operación :"
         Height          =   195
         Left            =   960
         TabIndex        =   9
         Top             =   990
         Width           =   1890
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Año :"
         Height          =   195
         Left            =   2850
         TabIndex        =   8
         Top             =   330
         Width           =   375
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Número Correlativo del Asiento :"
         Height          =   195
         Left            =   585
         TabIndex        =   7
         Top             =   1485
         Width           =   2265
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Doc. Identidad :"
         Height          =   195
         Left            =   1170
         TabIndex        =   6
         Top             =   1965
         Width           =   1725
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 2"
         Height          =   195
         Left            =   6915
         TabIndex        =   5
         Top             =   1725
         Width           =   540
      End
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
      Left            =   7245
      TabIndex        =   19
      Top             =   7635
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
      Left            =   2850
      TabIndex        =   18
      Top             =   7635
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
      Left            =   1290
      TabIndex        =   17
      Top             =   7635
      Width           =   1485
   End
   Begin VB.Frame Frame2 
      Height          =   1875
      Left            =   120
      TabIndex        =   11
      Top             =   2565
      Width           =   13125
      Begin NumBoxProject.NumBox TxtFechaEmiComproPag 
         Height          =   285
         Left            =   2925
         TabIndex        =   27
         Top             =   630
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   503
         TypeVal         =   3
         Mask            =   "99/99/9999"
         Formato         =   "dd/MM/yyyy"
         AllowedMask     =   0
         MaskLen         =   20
         Aling           =   2
         Text            =   ""
         CanEmpty        =   -1
         ShowError       =   0
         Locked          =   0   'False
         Enabled         =   -1  'True
         BackColor       =   -2147483633
         ForeColor       =   -2147483630
         DecimalNumber   =   0
      End
      Begin VB.TextBox TxtMontoCtaCobrar 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2925
         TabIndex        =   25
         Top             =   960
         Width           =   2400
      End
      Begin VB.TextBox TxtApellNom 
         Height          =   285
         Left            =   2925
         MaxLength       =   100
         TabIndex        =   13
         Top             =   255
         Width           =   8490
      End
      Begin VB.ComboBox CboEOp 
         Height          =   315
         Left            =   2925
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   1320
         Width           =   8130
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Monto de Cada Cta. por Cobrar :"
         Height          =   195
         Left            =   615
         TabIndex        =   24
         Top             =   1005
         Width           =   2295
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Apellidos y Nombres o Razón Social :"
         Height          =   195
         Left            =   225
         TabIndex        =   16
         Top             =   315
         Width           =   2640
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fecha de Emisión Comprobante Pago :"
         Height          =   195
         Left            =   120
         TabIndex        =   15
         Top             =   660
         Width           =   2760
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Estado Operacion :"
         Height          =   195
         Left            =   1485
         TabIndex        =   14
         Top             =   1380
         Width           =   1365
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00404040&
      Height          =   3915
      Left            =   120
      TabIndex        =   20
      Top             =   3630
      Width           =   13125
      Begin GridEX20.GridEX DatosDetalle 
         Height          =   3360
         Left            =   120
         TabIndex        =   21
         Top             =   360
         Width           =   12855
         _ExtentX        =   22675
         _ExtentY        =   5927
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "FrmSaldoCuenta12.frx":0000
         Column(2)       =   "FrmSaldoCuenta12.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "FrmSaldoCuenta12.frx":016C
         FormatStyle(2)  =   "FrmSaldoCuenta12.frx":02A4
         FormatStyle(3)  =   "FrmSaldoCuenta12.frx":0354
         FormatStyle(4)  =   "FrmSaldoCuenta12.frx":0408
         FormatStyle(5)  =   "FrmSaldoCuenta12.frx":04E0
         FormatStyle(6)  =   "FrmSaldoCuenta12.frx":0598
         ImageCount      =   0
         PrinterProperties=   "FrmSaldoCuenta12.frx":0678
      End
   End
End
Attribute VB_Name = "Frm030300SaldoCuenta12"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CboAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    CboMes.SetFocus
End If
End Sub

Private Sub CboEOp_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If CmdGrabar.Visible = True Then CmdGrabar.SetFocus
End If
End Sub

Private Sub CboMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Selecciona_Control(TxtCUO)
End If
End Sub

Private Sub CboTipoDocIdentidad_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Selecciona_Control(TxtNumDocIdentidad)
End If
End Sub

Private Sub CmdCargar_Click()
Set Formulario = Forms.Add(Me.Name)
Consulta = "SELECT Num_Doc_Iden_Clie From CN_PLE_030300 WHERE Ano = '" & ANO & "' And Mes='" & Mes & "'"
eProcedimiento = "procCN_PLE_030300_Cargar"
FrmCargaInfoLibro2.CboAno.ListIndex = CboAno.ListIndex
FrmCargaInfoLibro2.CboMes.ListIndex = CboMes.ListIndex
FrmCargaInfoLibro2.CboMesF.ListIndex = 11
FrmCargaInfoLibro2.Show 1
Unload Me
End Sub

Private Sub CmdEliminar_Click()

If Trim(TxtCUO.Text) = "" Then
    MsgBox "No existe Codigo Unico de Operación " & vbLf & "Seleccione un Elemento de la Grilla", vbCritical, Me.Caption
    Call Selecciona_Control(TxtCUO)
    Exit Sub
End If

'VALIDANDO QUE ESTEN LLENOS LOS CAMPOS
If Trim(TxtNumCorre.Text) = "" Then
    MsgBox "No existe Número Correlativo " & vbLf & "Seleccione un Elemento de la Grilla", vbInformation, Me.Caption
    Call Selecciona_Control(TxtNumCorre)
    Exit Sub
End If
If Trim(TxtNumDocIdentidad.Text) = "" Then
    MsgBox "No existe Número de Doc. de Identidad ...." & vbLf & "Seleccione un Elemento de la Grilla", vbInformation, Me.Caption
    Call Selecciona_Control(TxtNumDocIdentidad)
    Exit Sub
End If
If Trim(TxtApellNom.Text) = "" Then
    MsgBox "No existe Apellidos y Nombres o Razón Social" & vbLf & "Seleccione un Elemento de la Grilla", vbInformation, Me.Caption
    Call Selecciona_Control(TxtApellNom)
    Exit Sub
End If
If Trim(TxtMontoCtaCobrar.Text) = "" Then
    MsgBox "No existe Monto de Cada Cta. por Cobrar" & vbLf & "Seleccione un Elemento de la Grilla", vbInformation, Me.Caption
    Call Selecciona_Control(TxtMontoCtaCobrar)
    Exit Sub
End If

    If MsgBox("Esta Seguro de Eliminar el Registro ?", vbQuestion + vbYesNo, "Eliminar") = vbYes Then
        Call EliminarRegistro
    End If
End Sub

Private Sub CmdGrabar_Click()
If Trim(TxtCUO.Text) = "" Then
    MsgBox "No Ingreso  el Codigo Unico de Operación ", vbCritical, Me.Caption
    Call Selecciona_Control(TxtCUO)
    Exit Sub
End If

'VALIDANDO QUE ESTEN LLENOS LOS CAMPOS
If Trim(TxtNumCorre.Text) = "" Then
    MsgBox "No Ingreso Numero Correlativo " & vbLf & "Ingrese Información ...", vbInformation, Me.Caption
    Call Selecciona_Control(TxtNumCorre)
    Exit Sub
End If
If Trim(TxtNumDocIdentidad.Text) = "" Then
    MsgBox "No Ingreso Número de Doc. de Identidad ...." & vbLf & "Ingrese Información...", vbInformation, Me.Caption
    Call Selecciona_Control(TxtNumDocIdentidad)
    Exit Sub
End If
If Trim(TxtApellNom.Text) = "" Then
    MsgBox "No Ingreso Apellidos y Nombres o Razón Social" & vbLf & "Ingrese Información...", vbInformation, Me.Caption
    Call Selecciona_Control(TxtApellNom)
    Exit Sub
End If
If Trim(TxtMontoCtaCobrar.Text) = "" Then
    MsgBox "No Ingreso Monto de Cada Cta. por Cobrar" & vbLf & "Ingrese Información...", vbInformation, Me.Caption
    Call Selecciona_Control(TxtMontoCtaCobrar)
    Exit Sub
End If

    If MsgBox("Esta Seguro de Grabar la Información ?", vbQuestion + vbYesNo, "Grabar") = vbYes Then
        Call GuardarDatos
    End If


End Sub

Private Sub CmdImprimir_Click()
Dim ANO As String
Dim Mes As String

ANO = CboAno.Text
Mes = Format(CboMes.ListIndex + 1, "00")

    'Call Imprimir_Libro_Inv_Bal030300("procCN_PLE_030300_Consultar", ANO, Mes, Me.Caption)
Call Exportar_Excel("procCN_PLE_030300_Consultar", ANO, Mes, Me.Caption)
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
    TxtApellNom.SetFocus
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

Call Carga_TblaCon2Campos(CboTipoDocIdentidad, "CN_Ple_TipDocIden", "TipDocIden", "Descripcion")

Call CargarDatos("procCN_PLE_030300_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
Call Entorno


End Sub


Private Sub TxtApellNom_KeyPress(KeyAscii As Integer)

    KeyAscii = valida_letras(KeyAscii)
  ' KeyAscii = Mayuscula(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtApellNom.Text) = "" Then
            MsgBox "Ingrese Información de Apellidos y Nombres o Razón Social", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtApellNom)
        Else
            TxtFechaEmiComproPag.SetFocus
        End If
        
    End If
End Sub

Private Sub TxtCUO_KeyPress(KeyAscii As Integer)
    KeyAscii = valida_letras(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtCUO.Text) = "" Then
            MsgBox "Ingrese Información de Codigo Unico de Operación", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtCUO)
        Else
            Call Selecciona_Control(TxtNumCorre)
        End If
    End If
End Sub
Private Sub TxtFechaEmiComproPag_KeyDown(KeyCode As Integer, Shift As Integer)
   
    If KeyCode = 13 Then
            Call Selecciona_Control(TxtMontoCtaCobrar)
    End If
End Sub

Private Sub TxtFechaEmiComproPag_LostFocus()
        If IsDate(TxtFechaEmiComproPag.Text) = True Then
            Call Selecciona_Control(TxtMontoCtaCobrar)
        Else
            MsgBox "Ingrese Fecha Correcta .... ", vbCritical, "Falta Ingresar"
            TxtFechaEmiComproPag.SetFocus
        End If
End Sub

Private Sub TxtMontoCtaCobrar_KeyPress(KeyAscii As Integer)
    KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtMontoCtaCobrar.Text) = "" Then
            MsgBox "Ingrese Información de Monto de cada Cta. por Pagar", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtMontoCtaCobrar)
        Else
            CboEOp.SetFocus
        End If
    End If
End Sub

Private Sub TxtMontoCtaCobrar_LostFocus()
TxtMontoCtaCobrar.Text = Format(TxtMontoCtaCobrar.Text, "###,###.#0")
End Sub

Private Sub txtNumCorre_KeyPress(KeyAscii As Integer)
    KeyAscii = valida_letras(KeyAscii)

    If KeyAscii = 13 Then
        If Trim(TxtNumCorre.Text) = "" Then
            MsgBox "Ingrese Información de Número Correlativo del Asiento", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtNumCorre)
        Else
            CboTipoDocIdentidad.SetFocus
        End If
    End If

End Sub

Private Sub TxtNumDocIdentidad_KeyPress(KeyAscii As Integer)
    KeyAscii = valida_letras(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtNumDocIdentidad.Text) = "" Then
            MsgBox "Ingrese Información de Número de Documento de Identidad", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtNumDocIdentidad)
        Else
            Call Selecciona_Control(TxtApellNom)
        End If
    End If
End Sub

Private Function GuardarDatos() As Boolean
    On Error GoTo SALTO_ERROR
    Dim CUO As String
    Dim NumCorre As String
    Dim TipoDocIde As String
    Dim NumDocIde As String
    Dim Apel As String
    Dim FechaEmiComproPag  As Date
    Dim MontoCtaxPagar As Double
    Dim EstadoOP As String
    
    CUO = Trim(TxtCUO.Text)
    NumCorre = TxtNumCorre.Text
    TipoDocIde = Left(Trim(CboTipoDocIdentidad), 1)
    NumDocIde = Trim(TxtNumDocIdentidad.Text)
    Apel = Trim(TxtApellNom.Text)
    FechaEmiComproPag = CDate(TxtFechaEmiComproPag.Text)
    MontoCtaxPagar = CDbl(TxtMontoCtaCobrar.Text)
    EstadoOP = Left(CboEOp.Text, InStr(CboEOp.Text, " ") - 1)
        
    strSQL = "EXEC procCN_PLE_030300_Grabar '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "', '" & CUO & "','" & NumCorre & "','" & TipoDocIde & "','" & NumDocIde & "','" & Apel & "','" & FechaEmiComproPag & "','" & MontoCtaxPagar & "','" & EstadoOP & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    GuardarDatos = True
    
    Call CargarDatos("procCN_PLE_030300_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
    Call Entorno
    Call Limpiar(Frm030300SaldoCuenta12)

    If CboAno.Enabled = True Then CboAno.SetFocus
    Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    GuardarDatos = False
End Function

Public Sub Entorno()
    With DatosDetalle
            .Columns("Ano").Width = 500
            .Columns("Ano").Caption = "Ano"
            
            .Columns("Mes").Width = 500
            .Columns("Mes").Caption = "Mes"
            
'
            .Columns("Cod_Unico_Ope").Width = 1000
            .Columns("Cod_Unico_Ope").Caption = "Cod. Unico Operación"
            
            .Columns("Num_Correla").Width = 1000
            .Columns("Num_Correla").Caption = "Num. Correlativo"
            
            .Columns("Tip_Doc_Iden_Clie").Width = 500
            .Columns("Tip_Doc_Iden_Clie").Caption = "Tip. Doc"
            
           .Columns("DescriTipDocIde").Width = 2500
           .Columns("DescriTipDocIde").Caption = "Descripcion"
           
           .Columns("Num_Doc_Iden_Clie").Width = 800
           .Columns("Num_Doc_Iden_Clie").Caption = "Num. Doc."
                                 
           .Columns("Fecha_Emision").Width = 500
           .Columns("Fecha_Emision").Caption = "Cod_TipDoc"
           
           .Columns("Fecha_Emision").Width = 500
           .Columns("Fecha_Emision").Caption = "Ser_Docum"
           
           .Columns("Fecha_Emision").Width = 1000
           .Columns("Fecha_Emision").Caption = "Num_Docum"
           
           .Columns("Fecha_Emision").Width = 1000
           .Columns("Fecha_Emision").Caption = "F. Emisión"
           
           .Columns("Apel_Nombre_o_Razon_Social").Width = 1500
           .Columns("Apel_Nombre_o_Razon_Social").Caption = "Apellido y Nombre o Razón Social"
           
           .Columns("Monto").Width = 1000
           .Columns("Monto").Caption = "Monto de Ctas. Cobrar"
           .Columns("Monto").TextAlignment = jgexAlignRight
            
           .Columns("Est_Operacion").Width = 500
           .Columns("Est_Operacion").Caption = "EO"
           .Columns("DescriEO").Width = 2000
           .Columns("DescriEO").Caption = "Estado Operación"
           
           .Columns("Est_Operacion").Width = 700
           .Columns("Est_Operacion").Caption = "Num_Correlativo"
           
    End With
End Sub
Private Function EliminarRegistro() As Boolean
    On Error GoTo SALTO_ERROR
                    
    Dim Cod_Unico_Ope As String
    Dim Num_Correla As String
    Dim Tip_Doc_Iden_Clie As String
    Dim Num_Doc_Iden_Clie As String
        
    Cod_Unico_Ope = Trim(TxtCUO.Text)
    Num_Correla = Trim(TxtNumCorre.Text)
    Tip_Doc_Iden_Clie = Left(Trim(CboTipoDocIdentidad.Text), 1)
    Num_Doc_Iden_Clie = Trim(TxtNumDocIdentidad.Text)
    
    
    strSQL = "EXEC procCN_PLE_030300_ELIMINAR '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "', '" & Cod_Unico_Ope & "','" & Num_Correla & "','" & Tip_Doc_Iden_Clie & "','" & Num_Doc_Iden_Clie & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    EliminarRegistro = True
    
    Call CargarDatos("procCN_PLE_030300_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
    Call Entorno
    Call Limpiar(Frm030300SaldoCuenta12)

      Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    EliminarRegistro = False
End Function

Public Sub Mostrar_Datos_Grilla()
    With DatosDetalle
 
            TxtCUO.Text = .Value(.Columns("Cod_Unico_Ope").Index)
            TxtNumCorre.Text = .Value(.Columns("Num_Correla").Index)
            Call Buscar_Dato_Combo(1, CboTipoDocIdentidad, .Value(.Columns("Tip_Doc_Iden_Clie").Index))
            TxtNumDocIdentidad.Text = .Value(.Columns("Num_Doc_Iden_Clie").Index)
            TxtApellNom.Text = .Value(.Columns("Apel_Nombre_o_Razon_Social").Index)
            TxtFechaEmiComproPag.Text = .Value(.Columns("Fecha_Emision").Index)
            TxtMontoCtaCobrar.Text = Format(.Value(.Columns("Monto").Index), "###,###.#0")
            Call Buscar_Dato_Combo(1, CboEOp, .Value(.Columns("Est_Operacion").Index))
    End With
            
End Sub

Public Sub Imprimir_Libro_Inv_Bal030300(ByVal Procedimiento As String, ByVal ANO As String, ByVal Mes As String, ByVal NomLibro As String)
    Dim sSQL As String
    
    Dim F As Integer
    
    Dim ObjExcel As Object
    Dim Libro As Object
    Dim Hoja As Object
    Dim NombreHoja As String

    Dim aux As String
    Dim i As Long
    Dim j As Long
    Dim SQL As String
    Dim ObjField As Variant
    Dim Var As String
    
    Dim L1 As String
    Dim L2 As String
    Dim Colu As Long
    Dim sColu As String
    Dim sColuf As String
    Dim Rango As String
      
i = 2
If ANO <> "" Then
    Set Libro = Nothing
    'Crear el Objeto para abrir archivos EXCEL
    Set ObjExcel = CreateObject("Excel.Application")
    ObjExcel.Visible = True
    'ObjExcel.DisplayAlerts = True
    
    'Creamos un nuevo libro
    Set Libro = ObjExcel.workbooks.Add
    Set Hoja = Libro.Sheets(1)
    Libro.Sheets(1).Select
    Libro.Sheets(1).Name = "Hoja1" 'NombreHoja
    
    
    ''° sSQL = "Exec procCN_PLE_031700_Consultar '" & eNumCorre & "'"
    sSQL = Procedimiento & " '" & ANO & "','" & Mes & "'"

    Set eRs = CargarRecordSetDesconectado(sSQL, cCONNECT)
    With Hoja
        .cells.Clear
        
        '°° Ancho de Columnas
        ObjExcel.Columns("A").ColumnWidth = 5.71
        ObjExcel.Columns("B").ColumnWidth = 5.71
        ObjExcel.Columns("C").ColumnWidth = 16.29
        ObjExcel.Columns("D").ColumnWidth = 13
        ObjExcel.Columns("E").ColumnWidth = 17.29
        ObjExcel.Columns("F").ColumnWidth = 42.29
        ObjExcel.Columns("G").ColumnWidth = 19.43
        ObjExcel.Columns("H").ColumnWidth = 40.57
        ObjExcel.Columns("I").ColumnWidth = 13.43
        ObjExcel.Columns("J").ColumnWidth = 10.43
        ObjExcel.Columns("K").ColumnWidth = 13.14
        ObjExcel.Columns("L").ColumnWidth = 16.29
        ObjExcel.Columns("M").ColumnWidth = 13.43
        ObjExcel.Columns("N").ColumnWidth = 14
        ObjExcel.Columns("O").ColumnWidth = 40.29
        ObjExcel.Columns("P").ColumnWidth = 16
        ObjExcel.Columns("Q").ColumnWidth = 25
        ObjExcel.Columns("R").ColumnWidth = 25
        ObjExcel.Columns("S").ColumnWidth = 12
        ObjExcel.Columns("T").ColumnWidth = 12
        ObjExcel.Columns("U").ColumnWidth = 2.71
        ObjExcel.Columns("V").ColumnWidth = 36.71
        
        'Titulo
        .cells(2, 3) = NomLibro
        .cells(2, 3).Interior.ColorIndex = 19                   ' Color fondo = Amarillo Suave
        .cells(2.3).Font.Size = 14                              ' tamaño de letra
        ObjExcel.Range("C2:F2").Select                          ' Selecciona grupo de celdas a Combinar
        ObjExcel.Selection.MergeCells = True                    ' Combina celdas
        ObjExcel.Range("C2:F2").Font.Name = "Arial"             ' Tipo de Letra
        ObjExcel.Range("C2:F2").Font.Size = "12"                ' Tamaño de Letra
        ObjExcel.Range("C2:F2").Font.fontStyle = "Negrita"      ' Estilo de la Letra
        'ObjExcel.Range("C2:K2").HorizontalAlignment = xlCenter
                                        
        '================================================================
        '°°° Colocando la Cabecera de la columnas en la Hoja de Excel
        '================================================================
        i = 1
                                           
        For Each ObjField In eRs.Fields
           .cells(4, i).Interior.ColorIndex = 8         'Color fondo = Celeste
            'If i > 1 Then
                .cells(4, i) = ObjField.Name
            'End If
            i = i + 1
        Next
                
                L1 = DevuelveLetra(i - 1)
         '°° Aplicando Borde a la cabecera
         '   Var = "A" & CInt(4) & ":V" & CInt(4)
            Var = "A" & CInt(4) & ":" & L1 + CStr(CInt(4))
            ObjExcel.Range(Var).Borders(1).LineStyle = 1
            ObjExcel.Range(Var).Borders(2).LineStyle = 1
            ObjExcel.Range(Var).Borders(8).LineStyle = 1
            ObjExcel.Range(Var).Borders(9).LineStyle = 1
                
        If eRs.RecordCount > 0 Then
            eRs.MoveLast
            eRs.MoveFirst
                        
            '°°° Detalle
                F = 4
            For j = 1 To eRs.RecordCount
                i = 1
                F = F + 1
                '°° Aplicando Borde al Detalle
                    'Var = "A" & CInt(F) & ":V" & CInt(F)
                     Var = "A" & CInt(F) & ":" & L1 + CStr(CInt(F))
                    ObjExcel.Range(Var).Borders(1).LineStyle = 1
                    ObjExcel.Range(Var).Borders(2).LineStyle = 1
                    ObjExcel.Range(Var).Borders(8).LineStyle = 1
                    ObjExcel.Range(Var).Borders(9).LineStyle = 1
                                
                .cells(F, i) = j
                For Each ObjField In eRs.Fields
                        If i = 13 Then
                                If IsNumeric(eRs.Fields(ObjField.Name)) Then
                                  .cells(F, i) = Format(eRs.Fields(ObjField.Name), "###,###.#0")
                                Else
                                  .cells(F, i) = eRs.Fields(ObjField.Name)
                                End If
                         Else
                            .cells(F, i) = eRs.Fields(ObjField.Name)
                        End If
                            i = i + 1
                Next
                 eRs.MoveNext
            Next j
        End If
             'Var = "A" & CInt(5) & ":V" & CInt(F)
             Var = "A" & CInt(5) & ":" & L1 + CStr(CInt(F))
            ObjExcel.Range(Var).Font.Name = "Arial"            ' Tipo de Letra
            ObjExcel.Range(Var).Font.Size = "9"                ' Tamaño de Letra
            '°°° FORMULAS PARA SUMAR
            '.cells(14, 1).Formula = "SubTotales"
            '.cells(14, 2).Formula = "=SUM(B2:B13)"
            
             .cells(F + 1, 1) = "TOTALES :"
            'For Colu = 1 To 16
                sColu = DevuelveLetra(13)
                Var = Trim(sColu) + Trim(Str(5)) & ":" & Trim(sColu) + Trim(Str(CInt(F)))
                .cells(F + 1, 13).Formula = "=SUM(" & Trim(Var) & ")"
                .cells(F + 1, 13).Interior.ColorIndex = 19
            'Next Colu
            
                    sColu = DevuelveLetra(13)
                    sColuf = DevuelveLetra(13)
                    Rango = Trim(sColu) + Trim(Str(CInt(F + 1))) & ":" & Trim(sColuf) + Trim(Str(CInt(F + 1)))
                    'ObjExcel.Range("F588:I588").Select
                    ObjExcel.Range(Rango).Select
                    'ObjExcel.Range(Rango).Select
                    ObjExcel.Selection.NumberFormat = "#,##0.00"
    
                    sColu = DevuelveLetra(13)
                    Var = sColu & CInt(F + 1) & ":" & L1 + CStr(CInt(F + 1))
                    ObjExcel.Range(Var).Borders(1).LineStyle = 1
                    ObjExcel.Range(Var).Borders(2).LineStyle = 1
                    ObjExcel.Range(Var).Borders(8).LineStyle = 1
                    ObjExcel.Range(Var).Borders(9).LineStyle = 1
                    
        
            
    End With

    MsgBox ("Reporte Generado Satisfactoriamente")
    
End If
End Sub
