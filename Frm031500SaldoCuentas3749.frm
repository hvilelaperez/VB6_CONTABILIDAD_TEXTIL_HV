VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form Frm031500SaldoCuentas3749 
   Caption         =   "3.15 LIBRO DE INVENTARIO Y BALANCES - DETALLE DEL SALDO DE LA CUENTA 37 ACTIVO DIFERIDO Y DE LA CUENTA 49 PASIVO DIFERIDO(PCGE)(2)"
   ClientHeight    =   8340
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   13785
   LinkTopic       =   "Form1"
   ScaleHeight     =   8340
   ScaleWidth      =   13785
   StartUpPosition =   3  'Windows Default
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
      Left            =   1215
      TabIndex        =   13
      Top             =   7620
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
      Left            =   2790
      TabIndex        =   12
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
      Left            =   7170
      TabIndex        =   11
      Top             =   7620
      Width           =   1485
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
      Left            =   4455
      TabIndex        =   1
      Top             =   7620
      Width           =   1485
   End
   Begin VB.Frame Frame1 
      Height          =   1950
      Left            =   45
      TabIndex        =   2
      Top             =   0
      Width           =   13665
      Begin VB.TextBox TxtNumCorre 
         Height          =   345
         Left            =   3315
         MaxLength       =   10
         TabIndex        =   6
         Top             =   1425
         Width           =   1875
      End
      Begin VB.ComboBox CboAno 
         Height          =   315
         Left            =   3300
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   315
         Width           =   1140
      End
      Begin VB.ComboBox CboMes 
         Height          =   315
         Left            =   5100
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   330
         Width           =   1620
      End
      Begin VB.TextBox TxtCUO 
         Height          =   345
         Left            =   3300
         MaxLength       =   40
         TabIndex        =   0
         Top             =   945
         Width           =   2670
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
         Height          =   600
         Left            =   7035
         TabIndex        =   3
         Top             =   225
         Width           =   1785
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Número Correlativo del Asiento :"
         Height          =   195
         Left            =   990
         TabIndex        =   10
         Top             =   1500
         Width           =   2265
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Año :"
         Height          =   195
         Left            =   2835
         TabIndex        =   9
         Top             =   375
         Width           =   375
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cod. Unico de Operación :"
         Height          =   195
         Left            =   1365
         TabIndex        =   8
         Top             =   1020
         Width           =   1890
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mes :"
         Height          =   195
         Left            =   4665
         TabIndex        =   7
         Top             =   375
         Width           =   390
      End
   End
   Begin VB.Frame Frame2 
      Height          =   2880
      Left            =   45
      TabIndex        =   14
      Top             =   1845
      Width           =   13665
      Begin VB.TextBox TxtCuentaContable 
         Height          =   315
         Left            =   11070
         MaxLength       =   24
         TabIndex        =   35
         Top             =   780
         Width           =   1995
      End
      Begin VB.TextBox TxtDeducciones 
         Alignment       =   1  'Right Justify
         Height          =   300
         Left            =   3285
         TabIndex        =   33
         Top             =   2175
         Width           =   2400
      End
      Begin VB.TextBox TxtAdiciones 
         Alignment       =   1  'Right Justify
         Height          =   300
         Left            =   3285
         TabIndex        =   31
         Top             =   1830
         Width           =   2400
      End
      Begin VB.TextBox TxtConceptoOperacion 
         Height          =   300
         Left            =   3285
         MaxLength       =   40
         TabIndex        =   29
         Top             =   1155
         Width           =   7155
      End
      Begin VB.TextBox TxtNumSerieComprobantePago 
         Height          =   345
         Left            =   11070
         MaxLength       =   20
         TabIndex        =   25
         Top             =   360
         Width           =   1995
      End
      Begin VB.ComboBox CboTipoComprobantePago 
         Height          =   315
         Left            =   3285
         Style           =   2  'Dropdown List
         TabIndex        =   24
         Top             =   390
         Width           =   4710
      End
      Begin VB.ComboBox CboEOp 
         Height          =   315
         Left            =   3285
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   2520
         Width           =   8130
      End
      Begin VB.TextBox TxtNumComproPago 
         Height          =   300
         Left            =   3285
         MaxLength       =   20
         TabIndex        =   16
         Top             =   810
         Width           =   2520
      End
      Begin VB.TextBox TxtSaldoFinal 
         Alignment       =   1  'Right Justify
         Height          =   300
         Left            =   3285
         TabIndex        =   15
         Top             =   1485
         Width           =   2400
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "Codigo de Cuenta Contable Aso. Obligación :"
         Height          =   195
         Left            =   7860
         TabIndex        =   34
         Top             =   825
         Width           =   3195
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Deducciones :"
         Height          =   195
         Left            =   2220
         TabIndex        =   32
         Top             =   2205
         Width           =   1035
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Adiciones :"
         Height          =   195
         Left            =   2475
         TabIndex        =   30
         Top             =   1860
         Width           =   780
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Num. Serie Comprobante  Pago :"
         Height          =   195
         Left            =   8715
         TabIndex        =   28
         Top             =   435
         Width           =   2325
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Comprobante Pago :"
         Height          =   195
         Left            =   1215
         TabIndex        =   27
         Top             =   420
         Width           =   2040
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 10"
         Height          =   195
         Left            =   7275
         TabIndex        =   26
         Top             =   180
         Width           =   630
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Estado Operacion :"
         Height          =   195
         Left            =   1890
         TabIndex        =   21
         Top             =   2580
         Width           =   1365
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Concepto o Descripción de la Operación :"
         Height          =   195
         Left            =   285
         TabIndex        =   20
         Top             =   1170
         Width           =   2970
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Num. de Compro.  de Pago :"
         Height          =   195
         Left            =   1200
         TabIndex        =   19
         Top             =   840
         Width           =   2010
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Saldo Final :"
         Height          =   195
         Left            =   2385
         TabIndex        =   18
         Top             =   1500
         Width           =   870
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00404040&
      Height          =   3915
      Left            =   45
      TabIndex        =   22
      Top             =   3645
      Width           =   13665
      Begin GridEX20.GridEX DatosDetalle 
         Height          =   3135
         Left            =   105
         TabIndex        =   23
         Top             =   660
         Width           =   13455
         _ExtentX        =   23733
         _ExtentY        =   5530
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm031500SaldoCuentas3749.frx":0000
         Column(2)       =   "Frm031500SaldoCuentas3749.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm031500SaldoCuentas3749.frx":016C
         FormatStyle(2)  =   "Frm031500SaldoCuentas3749.frx":02A4
         FormatStyle(3)  =   "Frm031500SaldoCuentas3749.frx":0354
         FormatStyle(4)  =   "Frm031500SaldoCuentas3749.frx":0408
         FormatStyle(5)  =   "Frm031500SaldoCuentas3749.frx":04E0
         FormatStyle(6)  =   "Frm031500SaldoCuentas3749.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm031500SaldoCuentas3749.frx":0678
      End
   End
End
Attribute VB_Name = "Frm031500SaldoCuentas3749"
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

Private Sub CboTipoComprobantePago_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 13 Then
        Call Selecciona_Control(TxtNumSerieComprobantePago)
    End If
                
End Sub

Private Sub CmdCargar_Click()
Set Formulario = Forms.Add(Me.Name)
Consulta = "SELECT Cod_Unico_Ope From Cn_PLE_031500 WHERE Ano = "
eProcedimiento = "procCn_PLE_031500_Cargar"
FrmCargaInfoLibro2.CboAno.ListIndex = CboAno.ListIndex
FrmCargaInfoLibro2.CboMes.ListIndex = CboMes.ListIndex
FrmCargaInfoLibro2.CboMesF.ListIndex = 11
FrmCargaInfoLibro2.Show 1
Unload Me
End Sub

Private Sub CmdEliminar_Click()
   '°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°° VALIDAR °°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°
   If ValidandoTextBox(Frm031500SaldoCuentas3749) = True Then
            If MsgBox("Esta Seguro de Eliminar el Registro ?", vbQuestion + vbYesNo, "Eliminar") = vbYes Then
                Call EliminarRegistro
            End If
   End If
End Sub

Private Sub CmdGrabar_Click()
    '°°°°°°°°°°°°°°°° VALIDAR °°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°
    If ValidandoTextBox(Frm031500SaldoCuentas3749) = True Then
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

    'Call Imprimir_Libro_Inv_Bal030300("procCN_PLE_030300_Consultar", ANO, Mes, Me.Caption)
Call Exportar_Excel("procCN_PLE_031500_Consultar", Ano, MES, Me.Caption)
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
    CboTipoComprobantePago.SetFocus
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

Call Carga_TblaCon2Campos(CboTipoComprobantePago, "CN_TiposDocum", "Doc_Sunat", "Des_TipDoc")

Call CargarDatos("procCN_PLE_031500_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
Call Entorno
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
            
            .Columns("Num_Correla").Width = 1000
            .Columns("Num_Correla").Caption = "Num_Correla"
                                 
            .Columns("Tip_Comp_Pago").Width = 850
            .Columns("Tip_Comp_Pago").Caption = "Tip_Comp_Pago"
            .Columns("DescriComproPago").Width = 1500
            .Columns("DescriComproPago").Caption = "Descripción de Comprobante"
            
            
            .Columns("Num_Serie_Comp_Pago").Width = 900
            .Columns("Num_Serie_Comp_Pago").Caption = "Serie"
               
           .Columns("Num_Comp_Pago").Width = 1500
           .Columns("Num_Comp_Pago").Caption = "Num_Comp_Pago"
           .Columns("Num_Comp_Pago").TextAlignment = jgexAlignRight
                                            
           .Columns("Cod_Cta_Contable").Width = 1500
           .Columns("Cod_Cta_Contable").Caption = "Cod_Cta_Contable"
           
           .Columns("Descri_Operacion").Width = 1500
           .Columns("Descri_Operacion").Caption = "Descri_Operacion"
           
           .Columns("Saldo_Final").Width = 1500
           .Columns("Saldo_Final").Caption = "Saldo_Final"
           .Columns("Saldo_Final").TextAlignment = jgexAlignRight
           
           .Columns("Adiciones").Width = 1500
           .Columns("Adiciones").Caption = "Adiciones"
           .Columns("Adiciones").TextAlignment = jgexAlignRight
           
           .Columns("Deducciones").Width = 1500
           .Columns("Deducciones").Caption = "Deducciones"
           .Columns("Deducciones").TextAlignment = jgexAlignRight
           
           .Columns("Cod_TipDoc").Width = 1500
           .Columns("Cod_TipDoc").Caption = "Cod_TipDoc"
       
           .Columns("Ser_Docum").Width = 1500
           .Columns("Ser_Docum").Caption = "Ser_Docum"
           
           .Columns("Num_Docum").Width = 1500
           .Columns("Num_Docum").Caption = "Num_Docum"
           
           .Columns("Num_Correlativo").Width = 1500
           .Columns("Num_Correlativo").Caption = "Num_Correlativo"
                                                                                         
           .Columns("Est_Operacion").Width = 500
           .Columns("Est_Operacion").Caption = "EO"
           .Columns("DescriEO").Width = 3100
           .Columns("DescriEO").Caption = "Estado Operación"
    End With
End Sub

Private Sub TxtAdiciones_KeyPress(KeyAscii As Integer)
    
    KeyAscii = Numeros_Con_Decimales(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtAdiciones.Text) = "" Then
            TxtAdiciones.Text = "0"
        End If
        Call Selecciona_Control(TxtDeducciones)
    End If
End Sub

Private Sub TxtAdiciones_LostFocus()
Call Formato_2Decimales(TxtAdiciones)
End Sub

Private Sub TxtConceptoOperacion_KeyPress(KeyAscii As Integer)
    KeyAscii = Mayuscula_Numeros(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtConceptoOperacion.Text) = "" Then
            MsgBox "Ingrese Información de Concepto de Operación ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtConceptoOperacion)
        Else
            Call Selecciona_Control(TxtSaldoFinal)
        End If
    End If
    
End Sub

Private Sub TxtCuentaContable_KeyPress(KeyAscii As Integer)
 KeyAscii = Numeros(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtCuentaContable.Text) = "" Then
            MsgBox "Ingrese Información de Cuenta Contable ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtCuentaContable)
        Else
            Call Selecciona_Control(TxtConceptoOperacion)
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

Private Sub TxtDeducciones_KeyPress(KeyAscii As Integer)

    KeyAscii = Numeros_Con_Decimales(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtDeducciones.Text) = "" Then
            TxtDeducciones.Text = 0
        End If
        CboEOp.SetFocus
    End If
    
End Sub

Private Sub TxtDeducciones_LostFocus()
Call Formato_2Decimales(TxtDeducciones)
End Sub

Private Sub TxtNumComprobantePago_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Selecciona_Control(TxtCuentaContable)
    End If
End Sub

Private Sub TxtNumComproPago_KeyPress(KeyAscii As Integer)
 KeyAscii = Mayuscula_Numeros(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtNumComproPago.Text) = "" Then
            MsgBox "Ingrese Información de el Número del Comprobante ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtNumComproPago)
        Else
            Call Selecciona_Control(TxtCuentaContable)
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
            CboTipoComprobantePago.SetFocus
        End If
    End If
End Sub

Private Sub TxtNumSerieComprobantePago_KeyPress(KeyAscii As Integer)
 KeyAscii = Mayuscula_Numeros(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtNumSerieComprobantePago.Text) = "" Then
            MsgBox "Ingrese Información de la Serie del Comprobante ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtNumSerieComprobantePago)
        Else
            Call Selecciona_Control(TxtNumComproPago)
        End If
    End If
End Sub

Private Sub TxtSaldoFinal_KeyPress(KeyAscii As Integer)
    KeyAscii = Numeros_Con_Decimales(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtSaldoFinal.Text) = "" Then
            MsgBox "Ingrese Información del Saldo Final ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtSaldoFinal)
        Else
            Call Selecciona_Control(TxtAdiciones)
        End If
    End If
        
End Sub

Private Sub TxtSaldoFinal_LostFocus()
Call Formato_2Decimales(TxtSaldoFinal)
End Sub

Private Function GuardarDatos() As Boolean
    On Error GoTo SALTO_ERROR
            
    Dim CodTipoComproPago As String
    Dim EstadoOP  As String
    Dim Ano As String
    Dim MES As String
    Dim TipDoc As String
    
    Ano = CboAno
    MES = Format(CboMes.ListIndex + 1, "00")
        
    CodTipoComproPago = Left(CboTipoComprobantePago, InStr(CboTipoComprobantePago, " ") - 1)
    TipDoc = IIf(CodTipoComproPago = "OT", "00", CodTipoComproPago)
    EstadoOP = Left(CboEOp.Text, InStr(CboEOp.Text, " ") - 1)
        
        
        
    strSQL = "EXEC procCN_PLE_031500_Grabar '" & CboAno & "','" & MES & "', '" & TxtCUO & "','" & TxtNumCorre & "','" & TipDoc & "','" & TxtNumSerieComprobantePago & "','" & TxtNumComproPago & "','" & TxtCuentaContable & "','" & TxtConceptoOperacion & "','" & CDbl(TxtSaldoFinal) & "','" & CDbl(TxtAdiciones) & "','" & CDbl(TxtDeducciones) & "','','','','','" & EstadoOP & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    GuardarDatos = True
                                                                                                                                                                                
     Call CargarDatos("procCN_PLE_031500_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
     Call Entorno
     Call Limpiar(Frm031500SaldoCuentas3749)

    If CboAno.Enabled = True Then CboAno.SetFocus
    Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    GuardarDatos = False
End Function

Public Sub Mostrar_Datos_Grilla()
Dim TipDoc As String
    With DatosDetalle
            
           Call BuscaMes_Combo(CboMes, .Value(.Columns("Mes").Index))
           TipDoc = IIf(.Value(.Columns("Tip_Comp_Pago").Index) = "00", "OT", .Value(.Columns("Tip_Comp_Pago").Index))
           Call Buscar_Dato_Combo(2, CboTipoComprobantePago, TipDoc)
           
           TxtCUO.Text = .Value(.Columns("Cod_Unico_Ope").Index)
           TxtNumCorre.Text = .Value(.Columns("Num_Correla").Index)
           TxtNumSerieComprobantePago.Text = .Value(.Columns("Num_Serie_Comp_Pago").Index)
           TxtNumComproPago.Text = .Value(.Columns("Num_Comp_Pago").Index)
           TxtCuentaContable.Text = .Value(.Columns("Cod_Cta_Contable").Index)
           TxtConceptoOperacion.Text = .Value(.Columns("Descri_Operacion").Index)
           
           TxtSaldoFinal.Text = Format(.Value(.Columns("Saldo_Final").Index), "###,###.#0")
           TxtAdiciones.Text = Format(.Value(.Columns("Adiciones").Index), "###,###.#0")
           TxtDeducciones.Text = Format(.Value(.Columns("Deducciones").Index), "###,###.#0")
           
           TxtConceptoOperacion.Text = .Value(.Columns("Descri_Operacion").Index)
'Cod_TipDoc CHAR(2),
'Ser_Docum CHAR(4),
'Num_Docum CHAR(20),
'Num_Correlativo char(12),
           Call Buscar_Dato_Combo(1, CboEOp, .Value(.Columns("Est_Operacion").Index))
    End With
            
End Sub
Private Function EliminarRegistro() As Boolean
    On Error GoTo SALTO_ERROR
                                          
    strSQL = "EXEC procCN_PLE_031500_ELIMINAR '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "','" & TxtCUO & "','" & TxtNumCorre & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    EliminarRegistro = True
    
    Call CargarDatos("procCN_PLE_031500_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
    Call Entorno
    Call Limpiar(Frm031500SaldoCuentas3749)

      Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    EliminarRegistro = False
End Function

Public Sub Exportar_Excel(ByVal Procedure As String, ByVal Ano As String, ByVal M1 As String, ByVal Titulo As String)
On Error GoTo hand
Dim oo As Object
Dim Ruta As String
Dim rsExportar As ADODB.Recordset

    strSQL = Procedure & " '" & Ano & "','" & M1 & "'"
    Set rsExportar = CargarRecordSetDesconectado(strSQL, cCONNECT)
     
    Ruta = App.Path & "\RptLista.xlt"
    Screen.MousePointer = 11
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", Titulo, rsExportar, vemp
    Set oo = Nothing
    Screen.MousePointer = 0
Exit Sub
hand:
    Screen.MousePointer = 0
    ErrorHandler err, "Reporte"
    Set oo = Nothing
End Sub

