VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "NumBox.ocx"
Begin VB.Form Frm030900SaldoCuentas34 
   Caption         =   "LIBRO DE INVENTARIOS Y BALANCES - DETALLE DEL SALDO DE LA CUENTA 34 - INTANGIBLES"
   ClientHeight    =   8340
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   13785
   LinkTopic       =   "Form1"
   ScaleHeight     =   8340
   ScaleWidth      =   13785
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1935
      Left            =   60
      TabIndex        =   1
      Top             =   0
      Width           =   13665
      Begin VB.TextBox TxtCUO 
         Height          =   345
         Left            =   4200
         MaxLength       =   40
         TabIndex        =   4
         Top             =   945
         Width           =   2670
      End
      Begin VB.ComboBox CboMes 
         Height          =   315
         Left            =   5100
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   315
         Width           =   1620
      End
      Begin VB.ComboBox CboAno 
         Height          =   315
         Left            =   3300
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   315
         Width           =   1140
      End
      Begin VB.TextBox TxtNumCorre 
         Height          =   345
         Left            =   4200
         MaxLength       =   10
         TabIndex        =   2
         Top             =   1320
         Width           =   1875
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mes :"
         Height          =   195
         Left            =   4665
         TabIndex        =   8
         Top             =   375
         Width           =   390
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cod. Unico de Operación :"
         Height          =   195
         Left            =   2250
         TabIndex        =   7
         Top             =   1020
         Width           =   1890
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Año :"
         Height          =   195
         Left            =   2835
         TabIndex        =   6
         Top             =   375
         Width           =   375
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Número Correlativo del Asiento :"
         Height          =   195
         Left            =   1875
         TabIndex        =   5
         Top             =   1395
         Width           =   2265
      End
   End
   Begin VB.Frame Frame2 
      Height          =   2760
      Left            =   60
      TabIndex        =   13
      Top             =   1830
      Width           =   13665
      Begin VB.TextBox TxtCodCtaContable 
         Height          =   315
         Left            =   4215
         MaxLength       =   24
         TabIndex        =   24
         Top             =   600
         Width           =   2520
      End
      Begin VB.ComboBox CboEOp 
         Height          =   315
         Left            =   4215
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   2040
         Width           =   8130
      End
      Begin VB.TextBox TxtDescriIntangible 
         Height          =   300
         Left            =   4215
         MaxLength       =   40
         TabIndex        =   16
         Top             =   990
         Width           =   7170
      End
      Begin VB.TextBox TxtValorContableIntangible 
         Alignment       =   1  'Right Justify
         Height          =   300
         Left            =   4215
         TabIndex        =   15
         Top             =   1365
         Width           =   2400
      End
      Begin VB.TextBox TxtAmortizacionContableAcum 
         Alignment       =   1  'Right Justify
         Height          =   300
         Left            =   4215
         TabIndex        =   14
         Top             =   1680
         Width           =   2400
      End
      Begin NumBoxProject.NumBox TxtFechaInicioOperacion 
         Height          =   300
         Left            =   4215
         TabIndex        =   27
         Top             =   225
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
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha de Inicio de Operación :"
         Height          =   195
         Left            =   1980
         TabIndex        =   26
         Top             =   285
         Width           =   2190
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Codigo de la Cuenta Contable Asociada a la Obligación :"
         Height          =   195
         Left            =   165
         TabIndex        =   25
         Top             =   645
         Width           =   4005
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion del Intangible :"
         Height          =   195
         Left            =   2250
         TabIndex        =   21
         Top             =   1035
         Width           =   1920
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Estado Operacion :"
         Height          =   195
         Left            =   2805
         TabIndex        =   20
         Top             =   2070
         Width           =   1365
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Valor Contable del Intangible :"
         Height          =   195
         Left            =   2055
         TabIndex        =   19
         Top             =   1395
         Width           =   2115
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "Amortizacion Contable Acumulada :"
         Height          =   195
         Left            =   1665
         TabIndex        =   18
         Top             =   1725
         Width           =   2505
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
      Left            =   4365
      TabIndex        =   12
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
      Left            =   7080
      TabIndex        =   11
      Top             =   7650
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
      Left            =   2700
      TabIndex        =   10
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
      Left            =   1125
      TabIndex        =   9
      Top             =   7650
      Width           =   1485
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00404040&
      Height          =   3915
      Left            =   60
      TabIndex        =   22
      Top             =   3675
      Width           =   13710
      Begin GridEX20.GridEX DatosDetalle 
         Height          =   3255
         Left            =   60
         TabIndex        =   23
         Top             =   540
         Width           =   13560
         _ExtentX        =   23918
         _ExtentY        =   5741
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm030900SaldoCuentas34.frx":0000
         Column(2)       =   "Frm030900SaldoCuentas34.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm030900SaldoCuentas34.frx":016C
         FormatStyle(2)  =   "Frm030900SaldoCuentas34.frx":02A4
         FormatStyle(3)  =   "Frm030900SaldoCuentas34.frx":0354
         FormatStyle(4)  =   "Frm030900SaldoCuentas34.frx":0408
         FormatStyle(5)  =   "Frm030900SaldoCuentas34.frx":04E0
         FormatStyle(6)  =   "Frm030900SaldoCuentas34.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm030900SaldoCuentas34.frx":0678
      End
   End
End
Attribute VB_Name = "Frm030900SaldoCuentas34"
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
    Call Selecciona_Control(TxtCUO)
End If
End Sub

Private Sub CmdEliminar_Click()
   '°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°° VALIDAR °°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°
   If ValidandoTextBox(Frm030900SaldoCuentas34) = True Then
            If MsgBox("Esta Seguro de Eliminar el Registro ?", vbQuestion + vbYesNo, "Eliminar") = vbYes Then
                Call EliminarRegistro
            End If
   End If
End Sub

Private Sub CmdGrabar_Click()
    '°°°°°°°°°°°°°°°° VALIDAR °°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°
    If ValidandoTextBox(Frm030900SaldoCuentas34) = True Then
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

Call Exportar_Excel("procCN_PLE_030900_Consultar", Ano, MES, Me.Caption)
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
    TxtFechaInicioOperacion.SetFocus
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

Call CargarDatos("procCN_PLE_030900_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
Call Entorno
End Sub

Private Sub TxtAmortizacionContableAcum_KeyPress(KeyAscii As Integer)
    KeyAscii = Numeros_Con_Decimales(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtAmortizacionContableAcum.Text) = "" Then
            MsgBox "Ingrese Información de Amortización Contable de Acumulada", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtAmortizacionContableAcum)
        Else
            CboEOp.SetFocus
        End If
    End If
End Sub

Private Sub TxtAmortizacionContableAcum_LostFocus()
    TxtAmortizacionContableAcum.Text = Format(TxtAmortizacionContableAcum.Text, "###,###.#0")
End Sub

Private Sub TxtCodCtaContable_KeyPress(KeyAscii As Integer)
    KeyAscii = Numeros(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtCodCtaContable.Text) = "" Then
            MsgBox "Ingrese Información de Codigo de Cuenta Contable", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtCodCtaContable)
        Else
            Call Selecciona_Control(TxtDescriIntangible)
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


Private Sub TxtDescriIntangible_KeyPress(KeyAscii As Integer)
    KeyAscii = valida_letras(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtDescriIntangible.Text) = "" Then
            MsgBox "Ingrese Información de Descripción Intangible", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtDescriIntangible)
        Else
            Call Selecciona_Control(TxtValorContableIntangible)
        End If
    End If
End Sub

Private Sub TxtFechaInicioOperacion_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then
            Call Selecciona_Control(TxtCodCtaContable)
    End If
End Sub

Private Sub TxtFechaInicioOperacion_LostFocus()
    If TxtNumCorre.Enabled = True Then
        If IsDate(TxtFechaInicioOperacion.Text) = True Then
            Call Selecciona_Control(TxtCodCtaContable)
        Else
            MsgBox "Ingrese Fecha Correcta .... ", vbCritical, "Falta Ingresar"
            TxtFechaInicioOperacion.SetFocus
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
            TxtFechaInicioOperacion.SetFocus
        End If
    End If
End Sub

Private Function GuardarDatos() As Boolean
    On Error GoTo SALTO_ERROR
            
    Dim EstadoOP  As String
    Dim Ano As String
    Dim MES As String
    
    
    Ano = CboAno
    MES = Format(CboMes.ListIndex + 1, "00")
    EstadoOP = Trim(Left(CboEOp.Text, InStr(CboEOp.Text, " ") - 1))
                                                                                                                                  
    strSQL = "EXEC procCN_PLE_030900_Grabar '" & CboAno & "','" & MES & "', '" & Trim(TxtCUO.Text) & "','" & Trim(TxtNumCorre.Text) & "','" & TxtFechaInicioOperacion.Text & "','" & Trim(TxtCodCtaContable.Text) & "','" & Trim(TxtDescriIntangible.Text) & "','" & CDbl(TxtValorContableIntangible.Text) & "','" & CDbl(TxtAmortizacionContableAcum.Text) & "','" & EstadoOP & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    GuardarDatos = True
                                                                                                                                                                                              
     Call CargarDatos("procCN_PLE_030900_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
     Call Entorno
     Call Limpiar(Frm030900SaldoCuentas34)
     

    If CboAno.Enabled = True Then CboAno.SetFocus
    Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    GuardarDatos = False
End Function


Private Function EliminarRegistro() As Boolean
    On Error GoTo SALTO_ERROR
      
    strSQL = "EXEC procCN_PLE_030900_ELIMINAR '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "','" & Trim(TxtCUO.Text) & "','" & Trim(TxtNumCorre.Text) & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    EliminarRegistro = True

    Call CargarDatos("procCN_PLE_030900_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
    Call Entorno
    Call Limpiar(Frm030900SaldoCuentas34)

      Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    EliminarRegistro = False
End Function

Private Sub TxtValorContableIntangible_KeyPress(KeyAscii As Integer)
    KeyAscii = Numeros_Con_Decimales(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtValorContableIntangible.Text) = "" Then
            MsgBox "Ingrese Información de Valor Contable Intangible", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtValorContableIntangible)
        Else
            Call Selecciona_Control(TxtAmortizacionContableAcum)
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
                                 
           .Columns("Num_Correla").Width = 850
           .Columns("Num_Correla").Caption = "Num_Correla"
            
           .Columns("Fecha_Ini_Ope").Width = 1000
           .Columns("Fecha_Ini_Ope").Caption = "Fecha_Ini_Ope"
           
           .Columns("Cod_CtaContable").Width = 1000
           .Columns("Cod_CtaContable").Caption = "Cod_CtaContable"
           
           .Columns("Descri_Intangible").Width = 1500
           .Columns("Descri_Intangible").Caption = "Descri_Intangible"
           
           .Columns("Valor_Conta_Intangible").Width = 1500
           .Columns("Valor_Conta_Intangible").Caption = "Valor_Conta_Intangible"
           .Columns("Valor_Conta_Intangible").TextAlignment = jgexAlignRight
           
           .Columns("Amorti_Conta_Acum").Width = 1500
           .Columns("Amorti_Conta_Acum").Caption = "Amorti_Conta_Acum"
           .Columns("Amorti_Conta_Acum").TextAlignment = jgexAlignRight
                                 
           .Columns("Est_Operacion").Width = 500
           .Columns("Est_Operacion").Caption = "EO"
           .Columns("DescriEO").Width = 3100
           .Columns("DescriEO").Caption = "Estado Operación"
    End With
End Sub
Public Sub Mostrar_Datos_Grilla()
Dim TipDoc As String
    With DatosDetalle
            
           Call BuscaMes_Combo(CboMes, .Value(.Columns("Mes").Index))
           
           TxtCUO.Text = .Value(.Columns("Cod_Unico_Ope").Index)
           TxtNumCorre.Text = .Value(.Columns("Num_Correla").Index)
           TxtFechaInicioOperacion.Text = .Value(.Columns("Fecha_Ini_Ope").Index)
           
           TxtCodCtaContable.Text = .Value(.Columns("Cod_CtaContable").Index)
           TxtDescriIntangible.Text = .Value(.Columns("Descri_Intangible").Index)
                      
           TxtValorContableIntangible.Text = .Value(.Columns("Valor_Conta_Intangible").Index)
           TxtAmortizacionContableAcum.Text = .Value(.Columns("Amorti_Conta_Acum").Index)
           
           Call Buscar_Dato_Combo(1, CboEOp, .Value(.Columns("Est_Operacion").Index))
           
           
    End With
            
End Sub

Private Sub TxtValorContableIntangible_LostFocus()
    TxtValorContableIntangible.Text = Format(TxtValorContableIntangible.Text, "###,###.#0")
End Sub
