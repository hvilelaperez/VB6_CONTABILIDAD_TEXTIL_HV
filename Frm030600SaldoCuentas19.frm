VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "NumBox.ocx"
Begin VB.Form Frm030600SaldoCuentas19 
   Caption         =   "LIBRO DE INVENTARIOS Y BALANCES - DETALLE DEL SALDO DE LA CUENTA 19 ESTIMACIÓN DE CUENTAS DE COBRANZA DUDOSA"
   ClientHeight    =   8340
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   13785
   LinkTopic       =   "Form1"
   ScaleHeight     =   8340
   ScaleWidth      =   13785
   StartUpPosition =   3  'Windows Default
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
      Left            =   2745
      TabIndex        =   29
      Top             =   7650
      Width           =   1485
   End
   Begin VB.Frame Frame1 
      Height          =   2580
      Left            =   60
      TabIndex        =   13
      Top             =   0
      Width           =   13665
      Begin VB.TextBox TxtNumDocIdentidadDeudor 
         Height          =   315
         Left            =   3960
         MaxLength       =   15
         TabIndex        =   19
         Top             =   2070
         Width           =   2520
      End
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
         Left            =   8325
         TabIndex        =   18
         Top             =   270
         Width           =   1770
      End
      Begin VB.ComboBox CboTipoDocIdentidadDeudor 
         Height          =   315
         Left            =   3960
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   1710
         Width           =   4710
      End
      Begin VB.TextBox TxtCUO 
         Height          =   345
         Left            =   3945
         MaxLength       =   40
         TabIndex        =   16
         Top             =   930
         Width           =   2670
      End
      Begin VB.ComboBox CboMes 
         Height          =   315
         Left            =   5760
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   315
         Width           =   1620
      End
      Begin VB.ComboBox CboAno 
         Height          =   315
         Left            =   3945
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   300
         Width           =   1140
      End
      Begin VB.TextBox TxtNumCorre 
         Height          =   345
         Left            =   3960
         MaxLength       =   10
         TabIndex        =   14
         Top             =   1320
         Width           =   1875
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Número de Documento de Identidad del Deudor :"
         Height          =   195
         Left            =   405
         TabIndex        =   26
         Top             =   2115
         Width           =   3495
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 2"
         Height          =   195
         Left            =   8685
         TabIndex        =   25
         Top             =   1785
         Width           =   540
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Documento de Identidad del Deudor :"
         Height          =   195
         Left            =   660
         TabIndex        =   24
         Top             =   1740
         Width           =   3255
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mes :"
         Height          =   195
         Left            =   5310
         TabIndex        =   23
         Top             =   375
         Width           =   390
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cod. Unico de Operación :"
         Height          =   195
         Left            =   2025
         TabIndex        =   22
         Top             =   1020
         Width           =   1890
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Año :"
         Height          =   195
         Left            =   3480
         TabIndex        =   21
         Top             =   375
         Width           =   375
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Número Correlativo del Asiento :"
         Height          =   195
         Left            =   1665
         TabIndex        =   20
         Top             =   1365
         Width           =   2265
      End
   End
   Begin VB.Frame Frame2 
      Height          =   2625
      Left            =   60
      TabIndex        =   4
      Top             =   2475
      Width           =   13665
      Begin VB.TextBox TxtNumComprobantePago 
         Height          =   345
         Left            =   3930
         MaxLength       =   20
         TabIndex        =   34
         Top             =   1230
         Width           =   1875
      End
      Begin VB.TextBox TxtNumSerie 
         Height          =   345
         Left            =   3930
         MaxLength       =   24
         TabIndex        =   33
         Top             =   870
         Width           =   1875
      End
      Begin VB.ComboBox CboTipoComprobante 
         Height          =   315
         Left            =   3930
         Style           =   2  'Dropdown List
         TabIndex        =   30
         Top             =   540
         Width           =   4710
      End
      Begin VB.ComboBox CboEOp 
         Height          =   315
         Left            =   3930
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   2250
         Width           =   8130
      End
      Begin VB.TextBox TxtApellidoNomDeudor 
         Height          =   315
         Left            =   3930
         MaxLength       =   100
         TabIndex        =   6
         Top             =   195
         Width           =   7170
      End
      Begin VB.TextBox TxtMontoDeudor 
         Alignment       =   1  'Right Justify
         Height          =   300
         Left            =   3930
         TabIndex        =   5
         Top             =   1920
         Width           =   2400
      End
      Begin NumBoxProject.NumBox TxtFechaEmisionComprobante 
         Height          =   300
         Left            =   3930
         TabIndex        =   8
         Top             =   1590
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   529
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
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Número de Comprobante de Pagol Cuenta Provi. :"
         Height          =   195
         Left            =   345
         TabIndex        =   36
         Top             =   1305
         Width           =   3540
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Pago o Documento o Número de serie de Maquina :"
         Height          =   195
         Left            =   210
         TabIndex        =   35
         Top             =   930
         Width           =   3690
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Comprobante de Pago :"
         Height          =   195
         Left            =   1605
         TabIndex        =   32
         Top             =   570
         Width           =   2265
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 10"
         Height          =   195
         Left            =   8640
         TabIndex        =   31
         Top             =   615
         Width           =   630
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha de Emisión del Comprobante :"
         Height          =   195
         Left            =   1305
         TabIndex        =   12
         Top             =   1620
         Width           =   2595
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Apellidos y Nombres o Razón Social del Deudor :"
         Height          =   195
         Left            =   390
         TabIndex        =   11
         Top             =   255
         Width           =   3465
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Estado Operacion :"
         Height          =   195
         Left            =   2520
         TabIndex        =   10
         Top             =   2310
         Width           =   1365
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Monto de Cada Provision Deudor :"
         Height          =   195
         Left            =   1440
         TabIndex        =   9
         Top             =   1950
         Width           =   2445
      End
   End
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
      Left            =   4425
      TabIndex        =   3
      Top             =   7650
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
      Left            =   7125
      TabIndex        =   2
      Top             =   7650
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
      Left            =   1155
      TabIndex        =   1
      Top             =   7650
      Width           =   1485
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00404040&
      Height          =   3915
      Left            =   0
      TabIndex        =   27
      Top             =   3675
      Width           =   13710
      Begin GridEX20.GridEX DatosDetalle 
         Height          =   2820
         Left            =   60
         TabIndex        =   28
         Top             =   1050
         Width           =   13575
         _ExtentX        =   23945
         _ExtentY        =   4974
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm030600SaldoCuentas19.frx":0000
         Column(2)       =   "Frm030600SaldoCuentas19.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm030600SaldoCuentas19.frx":016C
         FormatStyle(2)  =   "Frm030600SaldoCuentas19.frx":02A4
         FormatStyle(3)  =   "Frm030600SaldoCuentas19.frx":0354
         FormatStyle(4)  =   "Frm030600SaldoCuentas19.frx":0408
         FormatStyle(5)  =   "Frm030600SaldoCuentas19.frx":04E0
         FormatStyle(6)  =   "Frm030600SaldoCuentas19.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm030600SaldoCuentas19.frx":0678
      End
   End
End
Attribute VB_Name = "Frm030600SaldoCuentas19"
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
    CmdGrabar.SetFocus
End If
End Sub

Private Sub CboMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    TxtCUO.SetFocus
End If
End Sub

Private Sub CboTipoComprobante_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Selecciona_Control(TxtNumSerie)
    End If
End Sub

Private Sub CboTipoDocIdentidadDeudor_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Selecciona_Control(TxtNumDocIdentidadDeudor)
End If
End Sub

Private Sub CmdCargar_Click()
Set Formulario = Forms.Add(Me.Name)
Consulta = "SELECT Cod_Unico_Ope From Cn_PLE_030600 WHERE Ano = "
eProcedimiento = "procCn_PLE_030600_Cargar"
FrmCargaInfoLibro2.CboAno.ListIndex = CboAno.ListIndex
FrmCargaInfoLibro2.CboMes.ListIndex = CboMes.ListIndex
FrmCargaInfoLibro2.CboMesF.ListIndex = 11
FrmCargaInfoLibro2.Show 1
Unload Me
End Sub

Private Sub CmdEliminar_Click()
   '°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°° VALIDAR °°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°
   If ValidandoTextBox(Frm030600SaldoCuentas19) = True Then
            If MsgBox("Esta Seguro de Eliminar el Registro ?", vbQuestion + vbYesNo, "Eliminar") = vbYes Then
                Call EliminarRegistro
            End If
   End If
End Sub

Private Sub CmdGrabar_Click()
    '°°°°°°°°°°°°°°°° VALIDAR °°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°
    If ValidandoTextBox(Frm030600SaldoCuentas19) = True Then
        If MsgBox("Esta Seguro de Grabar la Información ?", vbQuestion + vbYesNo, "Grabar") = vbYes Then
             Call GuardarDatos
        End If
    End If
End Sub

Private Sub CmdImprimir_Click()
Dim Ano As String
Dim MES As String

Ano = CboAno.Text
MES = Format(CboMes.ListIndex + 1, "00")

Call Exportar_Excel("procCN_PLE_030600_Consultar", Ano, MES, Me.Caption)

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
    TxtApellidoNomDeudor.SetFocus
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

Call Carga_TblaCon2Campos(CboTipoDocIdentidadDeudor, "CN_Ple_TipDocIden", "TipDocIden", "Descripcion")
Call Carga_TblaCon2Campos(CboTipoComprobante, "CN_TiposDocum", "Doc_Sunat", "Des_TipDoc")

Call CargarDatos("procCN_PLE_030600_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
Call Entorno
End Sub

Private Sub TxtApellidoNomDeudor_KeyPress(KeyAscii As Integer)
    KeyAscii = valida_letras(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtApellidoNomDeudor.Text) = "" Then
            MsgBox "Ingrese Información de Apellidos y Nombres del Deudor", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtApellidoNomDeudor)
        Else
            CboTipoComprobante.SetFocus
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

Private Sub TxtFechaEmisionComprobante_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
            Call Selecciona_Control(TxtMontoDeudor)
End If
End Sub

Private Sub TxtFechaEmisionComprobante_LostFocus()
    If TxtNumCorre.Enabled = True Then
        If IsDate(TxtFechaEmisionComprobante.Text) = True Then
            Call Selecciona_Control(TxtMontoDeudor)
        Else
            MsgBox "Ingrese Fecha Correcta .... ", vbCritical, "Falta Ingresar"
            TxtFechaEmisionComprobante.SetFocus
        End If
    End If
End Sub

Private Sub TxtMontoDeudor_KeyPress(KeyAscii As Integer)
    KeyAscii = Numeros_Con_Decimales(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtMontoDeudor.Text) = "" Then
            MsgBox "Ingrese Información Monto Cuenta por Cobrar del Deudor", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtMontoDeudor)
        Else
            CboEOp.SetFocus
        End If
    End If
End Sub

Private Sub TxtMontoDeudor_LostFocus()
    TxtMontoDeudor.Text = Format(TxtMontoDeudor.Text, "###,###.#0")
End Sub

Private Sub TxtNumComprobantePago_KeyPress(KeyAscii As Integer)
 KeyAscii = Mayuscula_Numeros(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtNumComprobantePago.Text) = "" Then
            MsgBox "Ingrese Información del Comprobante de Pago", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtNumComprobantePago)
        Else
            TxtFechaEmisionComprobante.SetFocus
        End If
    End If
End Sub

Private Sub TxtNumCorre_KeyPress(KeyAscii As Integer)
    KeyAscii = valida_letras(KeyAscii)

    If KeyAscii = 13 Then
        If Trim(TxtNumCorre.Text) = "" Then
            MsgBox "Ingrese Información de Número Correlativo del Asiento", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtNumCorre)
        Else
            CboTipoDocIdentidadDeudor.SetFocus
        End If
    End If
End Sub

Private Sub TxtNumDocIdentidadDeudor_KeyPress(KeyAscii As Integer)
 KeyAscii = Mayuscula_Numeros(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtNumDocIdentidadDeudor.Text) = "" Then
            MsgBox "Ingrese Información de el Número de Identidad del Deudor", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtNumDocIdentidadDeudor)
        Else
            Call Selecciona_Control(TxtApellidoNomDeudor)
        End If
    End If
End Sub

Private Sub TxtNumSerie_KeyPress(KeyAscii As Integer)
 KeyAscii = Mayuscula_Numeros(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtNumSerie.Text) = "" Then
            MsgBox "Ingrese Información de la Serie", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtNumSerie)
        Else
            Call Selecciona_Control(TxtNumComprobantePago)
        End If
    End If
End Sub

Private Function GuardarDatos() As Boolean
    On Error GoTo SALTO_ERROR
            
    Dim EstadoOP  As String
    Dim Ano As String
    Dim MES As String
    Dim TipDoc As String
    Dim TipCompro As String
    
    Ano = CboAno
    MES = Format(CboMes.ListIndex + 1, "00")
    TipDoc = Trim(Left(CboTipoDocIdentidadDeudor.Text, InStr(CboTipoDocIdentidadDeudor.Text, " ") - 1))
    TipCompro = Trim(Left(CboTipoComprobante.Text, InStr(CboTipoComprobante.Text, " ") - 1))
    EstadoOP = Trim(Left(CboEOp.Text, InStr(CboEOp.Text, " ") - 1))
                                                                                                                                  
    strSQL = "EXEC procCN_PLE_030600_Grabar '" & CboAno & "','" & MES & "', '" & Trim(TxtCUO.Text) & "','" & Trim(TxtNumCorre.Text) & "','" & Trim(TipDoc) & "','" & Trim(TxtNumDocIdentidadDeudor.Text) & "','" & Trim(TxtApellidoNomDeudor.Text) & "','" & Trim(TipCompro) & "','" & Trim(TxtNumSerie.Text) & "','" & Trim(TxtNumComprobantePago.Text) & "','" & TxtFechaEmisionComprobante.Text & "','" & CDbl(TxtMontoDeudor.Text) & "','" & EstadoOP & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    GuardarDatos = True

    Call CargarDatos("procCN_PLE_030600_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
    Call Entorno
    Call Limpiar(Frm030600SaldoCuentas19)
     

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
                                              
            .Columns("Cod_Unico_Ope").Width = 1200
            .Columns("Cod_Unico_Ope").Caption = "CUO"
            .Columns("Cod_Unico_Ope").TextAlignment = jgexAlignRight
                                 
            .Columns("Num_Correla").Width = 900
            .Columns("Num_Correla").Caption = "Num_Correla"
                      
            .Columns("Tip_Doc_Iden_Deudor").Width = 850
            .Columns("Tip_Doc_Iden_Deudor").Caption = "Tip_Doc_Iden_Deudor"
            .Columns("DescriTipDocDeudor").Width = 1700
            .Columns("DescriTipDocDeudor").Caption = "DescriTipDocDeudor"
            
            .Columns("Num_Doc_Iden_Deudor").Width = 1000
            .Columns("Num_Doc_Iden_Deudor").Caption = "Num_Doc_Iden_Deudor"
            .Columns("Apel_Nombre_o_Razon_Social").Width = 1000
            .Columns("Apel_Nombre_o_Razon_Social").Caption = "Apel_Nombre_o_Razon_Social"
                        
            .Columns("Tip_Compro_Pago_CtaCobrar").Width = 1000
            .Columns("Tip_Compro_Pago_CtaCobrar").Caption = "Tip_Compro_Pago_CtaCobrar"
            .Columns("DescriTipComproDeudor").Width = 1700
            .Columns("DescriTipComproDeudor").Caption = "DescriTipComproDeudor"
            
            .Columns("Pago_Doc_Num_Serie").Width = 1000
            .Columns("Pago_Doc_Num_Serie").Caption = "Pago_Doc_Num_Serie"
            .Columns("Num_Compro_Pago").Width = 1000
            .Columns("Num_Compro_Pago").Caption = "Num_Compro_Pago"
            .Columns("Fecha_Emision_Compro_Pago").Width = 1000
            .Columns("Fecha_Emision_Compro_Pago").Caption = "Fecha_Emision_Compro_Pago"
            
            .Columns("Monto_Provision").Width = 1500
           .Columns("Monto_Provision").Caption = "Monto_Provision"
           .Columns("Monto_Provision").TextAlignment = jgexAlignRight
                                 
           .Columns("Cod_TipDoc").Width = 0
           .Columns("Cod_TipDoc").Caption = "Adiciones"
           .Columns("Ser_Docum").Width = 0
           .Columns("Ser_Docum").Caption = "Ser_Docum"
           .Columns("Num_Docum").Width = 0
           .Columns("Num_Docum").Caption = "Num_Docum"
           .Columns("Num_Correlativo").Width = 0
           .Columns("Num_Correlativo").Caption = "Num_Correlativo"
           
           .Columns("Est_Operacion").Width = 500
           .Columns("Est_Operacion").Caption = "EO"
           .Columns("DescriEO").Width = 3100
           .Columns("DescriEO").Caption = "Estado Operación"
    End With
End Sub

Private Function EliminarRegistro() As Boolean
    On Error GoTo SALTO_ERROR
        
    Dim Ano As String
    Dim MES As String
    Dim TipDoc As String
        
    Ano = CboAno
    MES = Format(CboMes.ListIndex + 1, "00")
    TipDoc = Trim(Left(CboTipoDocIdentidadDeudor.Text, InStr(CboTipoDocIdentidadDeudor.Text, " ") - 1))
    
    
    
    strSQL = "EXEC procCN_PLE_030600_ELIMINAR '" & CboAno & "','" & MES & "','" & TxtCUO & "','" & TxtNumCorre & "','" & TipDoc & "','" & Trim(TxtNumDocIdentidadDeudor.Text) & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    EliminarRegistro = True
      
    Call CargarDatos("procCN_PLE_030600_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
    Call Entorno
    Call Limpiar(Frm030600SaldoCuentas19)

      Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    EliminarRegistro = False
End Function

Public Sub Mostrar_Datos_Grilla()
Dim TipDoc As String
Dim TipCompro As String

    With DatosDetalle
            
           Call BuscaMes_Combo(CboMes, .Value(.Columns("Mes").Index))
           TxtCUO.Text = .Value(.Columns("Cod_Unico_Ope").Index)
           TxtNumCorre.Text = .Value(.Columns("Num_Correla").Index)
                      
           TipCompro = IIf(.Value(.Columns("Tip_Compro_Pago_CtaCobrar").Index) = "00", "OT", .Value(.Columns("Tip_Compro_Pago_CtaCobrar").Index))
           Call Buscar_Dato_Combo(2, CboTipoComprobante, TipCompro)
           
           TipDoc = .Value(.Columns("Tip_Doc_Iden_Deudor").Index)
           Call Buscar_Dato_Combo(1, CboTipoDocIdentidadDeudor, TipDoc)
           
           TxtNumDocIdentidadDeudor.Text = .Value(.Columns("Num_Doc_Iden_Deudor").Index)
           TxtApellidoNomDeudor.Text = .Value(.Columns("Apel_Nombre_o_Razon_Social").Index)
           
           TxtNumSerie.Text = .Value(.Columns("Pago_Doc_Num_Serie").Index)
           TxtNumComprobantePago.Text = .Value(.Columns("Num_Compro_Pago").Index)
                      
           TxtFechaEmisionComprobante.Text = .Value(.Columns("Fecha_Emision_Compro_Pago").Index)
           
           TxtMontoDeudor.Text = Format(.Value(.Columns("Monto_Provision").Index), "###,###.#0")

' Cod_TipDoc, Ser_Docum, Num_Docum, Num_Correlativo,

           Call Buscar_Dato_Combo(1, CboEOp, .Value(.Columns("Est_Operacion").Index))
    End With
            
End Sub

