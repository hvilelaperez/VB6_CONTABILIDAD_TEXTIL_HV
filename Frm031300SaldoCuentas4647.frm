VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "NumBox.ocx"
Begin VB.Form Frm031300SaldoCuentas4647 
   Caption         =   $"Frm031300SaldoCuentas4647.frx":0000
   ClientHeight    =   8340
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   13785
   LinkTopic       =   "Form1"
   ScaleHeight     =   8340
   ScaleWidth      =   13785
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   2520
      Left            =   30
      TabIndex        =   1
      Top             =   0
      Width           =   13665
      Begin VB.TextBox TxtNumDocIdentidadTercero 
         Height          =   315
         Left            =   3945
         MaxLength       =   15
         TabIndex        =   7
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
         TabIndex        =   6
         Top             =   270
         Width           =   1770
      End
      Begin VB.ComboBox CboTipoDocIdentidadTercero 
         Height          =   315
         Left            =   3945
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   1710
         Width           =   4710
      End
      Begin VB.TextBox TxtCUO 
         Height          =   345
         Left            =   3945
         MaxLength       =   40
         TabIndex        =   4
         Top             =   930
         Width           =   2670
      End
      Begin VB.ComboBox CboMes 
         Height          =   315
         Left            =   5760
         Style           =   2  'Dropdown List
         TabIndex        =   3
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
         Left            =   3945
         MaxLength       =   10
         TabIndex        =   2
         Top             =   1320
         Width           =   1875
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Número de Documento de Identidad del Tercero :"
         Height          =   195
         Left            =   195
         TabIndex        =   14
         Top             =   2100
         Width           =   3525
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 2"
         Height          =   195
         Left            =   8685
         TabIndex        =   13
         Top             =   1785
         Width           =   540
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Documento de Identidad del Tercero :"
         Height          =   195
         Left            =   435
         TabIndex        =   12
         Top             =   1755
         Width           =   3285
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mes :"
         Height          =   195
         Left            =   5310
         TabIndex        =   11
         Top             =   375
         Width           =   390
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cod. Unico de Operación :"
         Height          =   195
         Left            =   2010
         TabIndex        =   10
         Top             =   990
         Width           =   1890
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Año :"
         Height          =   195
         Left            =   3510
         TabIndex        =   9
         Top             =   360
         Width           =   375
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Número Correlativo del Asiento :"
         Height          =   195
         Left            =   1635
         TabIndex        =   8
         Top             =   1395
         Width           =   2265
      End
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
      Left            =   2715
      TabIndex        =   28
      Top             =   7620
      Width           =   1485
   End
   Begin VB.Frame Frame2 
      Height          =   1920
      Left            =   30
      TabIndex        =   18
      Top             =   2415
      Width           =   13665
      Begin VB.TextBox TxtCuentaContable 
         Alignment       =   1  'Right Justify
         Height          =   300
         Left            =   3930
         TabIndex        =   31
         Top             =   825
         Width           =   2400
      End
      Begin VB.ComboBox CboEOp 
         Height          =   315
         Left            =   3930
         Style           =   2  'Dropdown List
         TabIndex        =   21
         Top             =   1470
         Width           =   8130
      End
      Begin VB.TextBox TxtApellidoNomTercero 
         Height          =   315
         Left            =   3930
         MaxLength       =   100
         TabIndex        =   20
         Top             =   495
         Width           =   7170
      End
      Begin VB.TextBox TxtMontoTercero 
         Alignment       =   1  'Right Justify
         Height          =   300
         Left            =   3930
         TabIndex        =   19
         Top             =   1140
         Width           =   2400
      End
      Begin NumBoxProject.NumBox TxtFechaEmisionComprobante 
         Height          =   300
         Left            =   3930
         TabIndex        =   22
         Top             =   165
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
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Código de la Cuenta Contable :"
         Height          =   195
         Left            =   1680
         TabIndex        =   32
         Top             =   885
         Width           =   2205
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 10"
         Height          =   195
         Left            =   8640
         TabIndex        =   27
         Top             =   615
         Width           =   630
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha de Emisión del Comprobante :"
         Height          =   195
         Left            =   1290
         TabIndex        =   26
         Top             =   210
         Width           =   2595
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Apellidos y Nombres o Razón Social del Tercero :"
         Height          =   195
         Left            =   375
         TabIndex        =   25
         Top             =   555
         Width           =   3495
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Estado Operacion :"
         Height          =   195
         Left            =   2535
         TabIndex        =   24
         Top             =   1515
         Width           =   1365
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Monto Pendiente de pago al Tercero :"
         Height          =   195
         Left            =   1185
         TabIndex        =   23
         Top             =   1200
         Width           =   2700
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
      Left            =   4395
      TabIndex        =   17
      Top             =   7620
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
      Left            =   7095
      TabIndex        =   16
      Top             =   7620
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
      Left            =   1125
      TabIndex        =   15
      Top             =   7620
      Width           =   1485
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00404040&
      Height          =   3855
      Left            =   30
      TabIndex        =   29
      Top             =   3675
      Width           =   13680
      Begin GridEX20.GridEX DatosDetalle 
         Height          =   3345
         Left            =   60
         TabIndex        =   30
         Top             =   405
         Width           =   13575
         _ExtentX        =   23945
         _ExtentY        =   5900
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm031300SaldoCuentas4647.frx":00A9
         Column(2)       =   "Frm031300SaldoCuentas4647.frx":0171
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm031300SaldoCuentas4647.frx":0215
         FormatStyle(2)  =   "Frm031300SaldoCuentas4647.frx":034D
         FormatStyle(3)  =   "Frm031300SaldoCuentas4647.frx":03FD
         FormatStyle(4)  =   "Frm031300SaldoCuentas4647.frx":04B1
         FormatStyle(5)  =   "Frm031300SaldoCuentas4647.frx":0589
         FormatStyle(6)  =   "Frm031300SaldoCuentas4647.frx":0641
         ImageCount      =   0
         PrinterProperties=   "Frm031300SaldoCuentas4647.frx":0721
      End
   End
End
Attribute VB_Name = "Frm031300SaldoCuentas4647"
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

Private Sub CboTipoDocIdentidadTercero_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Selecciona_Control(TxtNumDocIdentidadTercero)
End If
End Sub

Private Sub CmdCargar_Click()
Set Formulario = Forms.Add(Me.Name)
Consulta = "SELECT Cod_Unico_Ope From Cn_PLE_031300 WHERE Ano = "
eProcedimiento = "procCn_PLE_031300_Cargar"
FrmCargaInfoLibro2.CboAno.ListIndex = CboAno.ListIndex
FrmCargaInfoLibro2.CboMes.ListIndex = CboMes.ListIndex
FrmCargaInfoLibro2.CboMesF.ListIndex = 11
FrmCargaInfoLibro2.Show 1
Unload Me
End Sub

Private Sub CmdEliminar_Click()
   '°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°° VALIDAR °°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°
   If ValidandoTextBox(Frm031300SaldoCuentas4647) = True Then
            If MsgBox("Esta Seguro de Eliminar el Registro ?", vbQuestion + vbYesNo, "Eliminar") = vbYes Then
                Call EliminarRegistro
            End If
   End If
End Sub

Private Sub CmdGrabar_Click()
   '°°°°°°°°°°°°°°°° VALIDAR °°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°
    If ValidandoTextBox(Frm031300SaldoCuentas4647) = True Then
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

Call Exportar_Excel("procCN_PLE_031300_Consultar", Ano, MES, Me.Caption)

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
    TxtApellidoNomTercero.SetFocus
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

Call Carga_TblaCon2Campos(CboTipoDocIdentidadTercero, "CN_Ple_TipDocIden", "TipDocIden", "Descripcion")

Call CargarDatos("procCN_PLE_031300_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
Call Entorno

End Sub

Private Sub TxtApellidoNomTercero_KeyPress(KeyAscii As Integer)
    KeyAscii = Letras(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtApellidoNomTercero.Text) = "" Then
            MsgBox "Ingrese Información de Apellidos y Nombres del Deudor", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtApellidoNomTercero)
        Else
            Call Selecciona_Control(TxtCuentaContable)
        End If
    End If
End Sub

Private Sub TxtCuentaContable_KeyPress(KeyAscii As Integer)
    KeyAscii = Numeros(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtCuentaContable.Text) = "" Then
            MsgBox "Ingrese Información de Apellidos y Nombres del Deudor", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtCuentaContable)
        Else
            Call Selecciona_Control(TxtMontoTercero)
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
            Call Selecciona_Control(TxtApellidoNomTercero)
    End If
End Sub

Private Sub TxtFechaEmisionComprobante_LostFocus()
    If TxtNumCorre.Enabled = True Then
        If IsDate(TxtFechaEmisionComprobante.Text) = True Then
            Call Selecciona_Control(TxtApellidoNomTercero)
        Else
            MsgBox "Ingrese Fecha Correcta .... ", vbCritical, "Falta Ingresar"
            TxtFechaEmisionComprobante.SetFocus
        End If
    End If
End Sub

Private Sub TxtMontoTercero_KeyPress(KeyAscii As Integer)
    KeyAscii = Numeros_Con_Decimales(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtMontoTercero.Text) = "" Then
            MsgBox "Ingrese Información Monto Pendiente de Pago de Tercero", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtMontoTercero)
        Else
            CboEOp.SetFocus
        End If
    End If
End Sub

Private Sub TxtMontoTercero_LostFocus()
    TxtMontoTercero.Text = Format(TxtMontoTercero.Text, "###,###.#0")
End Sub

Private Sub TxtNumCorre_KeyPress(KeyAscii As Integer)
    KeyAscii = valida_letras(KeyAscii)

    If KeyAscii = 13 Then
        If Trim(TxtNumCorre.Text) = "" Then
            MsgBox "Ingrese Información de Número Correlativo del Asiento", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtNumCorre)
        Else
            CboTipoDocIdentidadTercero.SetFocus
        End If
    End If
End Sub

Private Sub TxtNumDocIdentidadTercero_KeyPress(KeyAscii As Integer)
 KeyAscii = Mayuscula_Numeros(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtNumDocIdentidadTercero.Text) = "" Then
            MsgBox "Ingrese Información del Número de Identidad del Tercero", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtNumDocIdentidadTercero)
        Else
            TxtFechaEmisionComprobante.SetFocus
        End If
    End If
End Sub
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
            
            .Columns("Tip_Doc_Iden_Tercero").Width = 850
            .Columns("Tip_Doc_Iden_Tercero").Caption = "Tip_Doc_Iden_Tercero"
            .Columns("DescriTipDocTercero").Width = 1700
            .Columns("DescriTipDocTercero").Caption = "DescriTipDocTercero"
            .Columns("Num_Doc_Iden_Tercero").Width = 1000
            .Columns("Num_Doc_Iden_Tercero").Caption = "Num_Doc_Iden_Tercero"
            
            .Columns("Fecha_Emi_Compro_Pago").Width = 1000
            .Columns("Fecha_Emi_Compro_Pago").Caption = "Fecha_Emi_Compro_Pago"
            
            .Columns("Apel_Nombre_Terceros").Width = 1000
            .Columns("Apel_Nombre_Terceros").Caption = "Apel_Nombre_Terceros"
            
            .Columns("Cod_CtaContable").Width = 1000
            .Columns("Cod_CtaContable").Caption = "Cod_CtaContable"
            
           .Columns("Monto_Pendi_Pago_Tercero").Width = 1500
           .Columns("Monto_Pendi_Pago_Tercero").Caption = "Monto_Pendi_Pago_Tercero"
           .Columns("Monto_Pendi_Pago_Tercero").TextAlignment = jgexAlignRight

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

Private Function GuardarDatos() As Boolean
    On Error GoTo SALTO_ERROR
            
    Dim EstadoOP  As String
    Dim Ano As String
    Dim MES As String
    Dim TipDoc As String
    
    Ano = CboAno
    MES = Format(CboMes.ListIndex + 1, "00")
    TipDoc = Trim(Left(CboTipoDocIdentidadTercero.Text, InStr(CboTipoDocIdentidadTercero.Text, " ") - 1))
    EstadoOP = Trim(Left(CboEOp.Text, InStr(CboEOp.Text, " ") - 1))
                                                                                                                                  
    strSQL = "EXEC procCN_PLE_031300_Grabar '" & CboAno & "','" & MES & "', '" & Trim(TxtCUO.Text) & "','" & Trim(TxtNumCorre.Text) & "','" & Trim(TipDoc) & "','" & Trim(TxtNumDocIdentidadTercero.Text) & "','" & TxtFechaEmisionComprobante.Text & "','" & Trim(TxtApellidoNomTercero.Text) & "','" & Trim(TxtCuentaContable.Text) & "','" & CDbl(TxtMontoTercero.Text) & "','" & EstadoOP & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    GuardarDatos = True

    Call CargarDatos("procCN_PLE_031300_Consultar", CboAno, MES, DatosDetalle)
    Call Entorno
    Call Limpiar(Frm031300SaldoCuentas4647)
     
    If CboAno.Enabled = True Then CboAno.SetFocus
    Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    GuardarDatos = False
End Function

Private Function EliminarRegistro() As Boolean
    On Error GoTo SALTO_ERROR
        
    Dim Ano As String
    Dim MES As String
    Dim TipDoc As String
        
    Ano = CboAno
    MES = Format(CboMes.ListIndex + 1, "00")
    TipDoc = Trim(Left(CboTipoDocIdentidadTercero.Text, InStr(CboTipoDocIdentidadTercero.Text, " ") - 1))
            
    strSQL = "EXEC procCN_PLE_031300_ELIMINAR '" & CboAno & "','" & MES & "','" & TxtCUO & "','" & TxtNumCorre & "','" & TipDoc & "','" & Trim(TxtNumDocIdentidadTercero.Text) & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    EliminarRegistro = True
                   
    Call CargarDatos("procCN_PLE_031300_Consultar", CboAno, MES, DatosDetalle)
    Call Entorno
    Call Limpiar(Frm031300SaldoCuentas4647)

      Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    EliminarRegistro = False
End Function

Public Sub Mostrar_Datos_Grilla()
Dim TipDoc As String

    With DatosDetalle
            
           Call BuscaMes_Combo(CboMes, .Value(.Columns("Mes").Index))
           TxtCUO.Text = .Value(.Columns("Cod_Unico_Ope").Index)
           TxtNumCorre.Text = .Value(.Columns("Num_Correla").Index)
                                 
           TipDoc = .Value(.Columns("Tip_Doc_Iden_Tercero").Index)
           Call Buscar_Dato_Combo(1, CboTipoDocIdentidadTercero, TipDoc)
                      
           TxtNumDocIdentidadTercero.Text = .Value(.Columns("Num_Doc_Iden_Tercero").Index)
           TxtFechaEmisionComprobante.Text = .Value(.Columns("Fecha_Emi_Compro_Pago").Index)
           TxtApellidoNomTercero.Text = .Value(.Columns("Apel_Nombre_Terceros").Index)
           TxtCuentaContable.Text = .Value(.Columns("Cod_CtaContable").Index)
           TxtMontoTercero.Text = Format(.Value(.Columns("Monto_Pendi_Pago_Tercero").Index), "###,###.#0")
           Call Buscar_Dato_Combo(1, CboEOp, .Value(.Columns("Est_Operacion").Index))
            ' Cod_TipDoc, Ser_Docum, Num_Docum, Num_Correlativo,
    End With
            
End Sub

