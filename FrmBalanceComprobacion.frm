VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form Frm031700BalanceComprobacion 
   Caption         =   "3.17 LIBRO DE INVENTARIOS Y BALANCES - BALANCE DE COMPROBACIÓN (3)"
   ClientHeight    =   9225
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   17430
   LinkTopic       =   "Form1"
   ScaleHeight     =   9225
   ScaleWidth      =   17430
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
      Height          =   600
      Left            =   4260
      TabIndex        =   49
      Top             =   8520
      Width           =   1485
   End
   Begin VB.Frame Frame1 
      Height          =   1470
      Left            =   75
      TabIndex        =   1
      Top             =   0
      Width           =   17325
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
         Height          =   570
         Left            =   7215
         TabIndex        =   47
         Top             =   225
         Width           =   1650
      End
      Begin VB.TextBox TxtPagoIR3Cat 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   3405
         MaxLength       =   24
         TabIndex        =   3
         Top             =   945
         Width           =   2295
      End
      Begin VB.ComboBox CboAno 
         Height          =   315
         Left            =   2970
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   270
         Width           =   1140
      End
      Begin VB.ComboBox CboMes 
         Height          =   315
         Left            =   4770
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   270
         Width           =   1620
      End
      Begin VB.Label LblDescriCuenta 
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   5745
         TabIndex        =   48
         Top             =   945
         Width           =   7200
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Cuenta Contable Utilizado en el Balance de Comprobanción :"
         Height          =   435
         Left            =   1005
         TabIndex        =   6
         Top             =   870
         Width           =   2700
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Año :"
         Height          =   195
         Left            =   2505
         TabIndex        =   5
         Top             =   360
         Width           =   375
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mes :"
         Height          =   195
         Left            =   4335
         TabIndex        =   4
         Top             =   360
         Width           =   390
      End
   End
   Begin VB.Frame Frame2 
      Height          =   3750
      Left            =   75
      TabIndex        =   10
      Top             =   1365
      Width           =   17325
      Begin VB.TextBox TxtAdiciones_ 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   3420
         MaxLength       =   12
         TabIndex        =   46
         Top             =   2850
         Width           =   1680
      End
      Begin VB.TextBox TxtDeducciones_ 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   8415
         MaxLength       =   12
         TabIndex        =   44
         Top             =   2820
         Width           =   1680
      End
      Begin VB.TextBox TxtResultadoNatGanancia 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   8415
         MaxLength       =   12
         TabIndex        =   41
         Top             =   2460
         Width           =   1680
      End
      Begin VB.TextBox TxtResultadoNatPerdida 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   3420
         MaxLength       =   12
         TabIndex        =   39
         Top             =   2505
         Width           =   1680
      End
      Begin VB.TextBox TxtCuentaBPasivo 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   8415
         MaxLength       =   12
         TabIndex        =   37
         Top             =   2085
         Width           =   1680
      End
      Begin VB.TextBox TxtCuentaBActivo 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   3420
         MaxLength       =   12
         TabIndex        =   35
         Top             =   2145
         Width           =   1680
      End
      Begin VB.TextBox TxtTransfHaber 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Height          =   330
         Left            =   8415
         MaxLength       =   12
         TabIndex        =   33
         Top             =   1725
         Width           =   1680
      End
      Begin VB.TextBox TxtTransfDebe 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Height          =   330
         Left            =   3420
         MaxLength       =   12
         TabIndex        =   31
         Top             =   1785
         Width           =   1680
      End
      Begin VB.TextBox TxtSaldoDicAcreedor 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   8415
         MaxLength       =   12
         TabIndex        =   29
         Top             =   1350
         Width           =   1680
      End
      Begin VB.TextBox TxtSaldoDicDeudor 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   3420
         MaxLength       =   12
         TabIndex        =   27
         Top             =   1395
         Width           =   1680
      End
      Begin VB.TextBox TxtSumaMayorHaber 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Height          =   330
         Left            =   8415
         MaxLength       =   12
         TabIndex        =   26
         Top             =   990
         Width           =   1680
      End
      Begin VB.TextBox TxtSumaMayorDebe 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Height          =   330
         Left            =   3420
         MaxLength       =   12
         TabIndex        =   25
         Top             =   1020
         Width           =   1680
      End
      Begin VB.TextBox TxtSaldoIniDebe 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   3420
         MaxLength       =   100
         TabIndex        =   22
         Top             =   240
         Width           =   1680
      End
      Begin VB.ComboBox CboEOp 
         Height          =   315
         Left            =   3405
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Top             =   3270
         Width           =   8130
      End
      Begin VB.TextBox TxtMovEjercicioHaber 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   8415
         MaxLength       =   24
         TabIndex        =   13
         Top             =   630
         Width           =   1695
      End
      Begin VB.TextBox TxtMovEjercicioDebe 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   3420
         MaxLength       =   12
         TabIndex        =   12
         Top             =   645
         Width           =   1680
      End
      Begin VB.TextBox TxtSaldoIniHaber 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   8415
         MaxLength       =   100
         TabIndex        =   11
         Top             =   270
         Width           =   1680
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         Caption         =   "Estado de la Operación :"
         Height          =   195
         Left            =   1605
         TabIndex        =   45
         Top             =   3300
         Width           =   1755
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         Caption         =   "Deducciones :"
         Height          =   195
         Left            =   7290
         TabIndex        =   43
         Top             =   2895
         Width           =   1035
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         Caption         =   "Adiciones :"
         Height          =   195
         Left            =   2565
         TabIndex        =   42
         Top             =   2910
         Width           =   780
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "Resultado por Naturaleza - Ganancias :"
         Height          =   195
         Left            =   5535
         TabIndex        =   40
         Top             =   2550
         Width           =   2790
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "Resultado por Naturaleza - Perdidas :"
         Height          =   195
         Left            =   705
         TabIndex        =   38
         Top             =   2595
         Width           =   2640
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta de Balance - Pasivo :"
         Height          =   195
         Left            =   6255
         TabIndex        =   36
         Top             =   2160
         Width           =   2070
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta de Balance - Activo :"
         Height          =   195
         Left            =   1305
         TabIndex        =   34
         Top             =   2235
         Width           =   2040
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Transferencia y Cancelaciones - Haber :"
         Height          =   195
         Left            =   5475
         TabIndex        =   32
         Top             =   1830
         Width           =   2850
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Transferencia y Cancelaciones - Debe :"
         Height          =   195
         Left            =   540
         TabIndex        =   30
         Top             =   1890
         Width           =   2805
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Saldo al 31 de Diciembre - Acreedor :"
         Height          =   195
         Left            =   5685
         TabIndex        =   28
         Top             =   1470
         Width           =   2640
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Saldo al 31 de Diciembre - Deudor :"
         Height          =   195
         Left            =   825
         TabIndex        =   24
         Top             =   1515
         Width           =   2520
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Suma del Mayor - Haber :"
         Height          =   195
         Left            =   6525
         TabIndex        =   23
         Top             =   1065
         Width           =   1800
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         Caption         =   "Suma del Mayor - Debe :"
         Height          =   195
         Left            =   1590
         TabIndex        =   19
         Top             =   1095
         Width           =   1755
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Movimiento del Ejercicio - Haber :"
         Height          =   195
         Left            =   5955
         TabIndex        =   18
         Top             =   720
         Width           =   2370
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Saldos Iniciales Haber :"
         Height          =   195
         Left            =   6660
         TabIndex        =   17
         Top             =   345
         Width           =   1665
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Saldos Iniciales Debe :"
         Height          =   195
         Left            =   1725
         TabIndex        =   16
         Top             =   300
         Width           =   1620
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Movimientos del Ejercicio - Debe :"
         Height          =   195
         Left            =   945
         TabIndex        =   15
         Top             =   705
         Width           =   2400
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
      Height          =   600
      Left            =   585
      TabIndex        =   9
      Top             =   8520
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
      Height          =   600
      Left            =   2295
      TabIndex        =   8
      Top             =   8520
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
      Height          =   600
      Left            =   6540
      TabIndex        =   7
      Top             =   8520
      Width           =   1485
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00404040&
      Height          =   4110
      Left            =   90
      TabIndex        =   20
      Top             =   4290
      Width           =   17295
      Begin GridEX20.GridEX DatosDetalle 
         Height          =   3630
         Left            =   75
         TabIndex        =   21
         Top             =   360
         Width           =   17115
         _ExtentX        =   30189
         _ExtentY        =   6403
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "FrmBalanceComprobacion.frx":0000
         Column(2)       =   "FrmBalanceComprobacion.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "FrmBalanceComprobacion.frx":016C
         FormatStyle(2)  =   "FrmBalanceComprobacion.frx":02A4
         FormatStyle(3)  =   "FrmBalanceComprobacion.frx":0354
         FormatStyle(4)  =   "FrmBalanceComprobacion.frx":0408
         FormatStyle(5)  =   "FrmBalanceComprobacion.frx":04E0
         FormatStyle(6)  =   "FrmBalanceComprobacion.frx":0598
         ImageCount      =   0
         PrinterProperties=   "FrmBalanceComprobacion.frx":0678
      End
   End
End
Attribute VB_Name = "Frm031700BalanceComprobacion"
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
        Call Selecciona_Control(TxtPagoIR3Cat)
    End If
End Sub

Private Sub CmdCargar_Click()
FrmCargaInfoLibro.CboAno.ListIndex = CboAno.ListIndex
FrmCargaInfoLibro.CboMes.ListIndex = CboMes.ListIndex
FrmCargaInfoLibro.Show 1
Unload Me
End Sub

Private Sub CmdEliminar_Click()
   If ValidandoTextBox(Frm031700BalanceComprobacion) = True Then

            If MsgBox("Esta Seguro de Eliminar el Registro ?", vbQuestion + vbYesNo, "Eliminar") = vbYes Then
                Call EliminarRegistro
            End If
    End If
End Sub

Private Sub CmdGrabar_Click()
    If ValidandoTextBox(Frm031700BalanceComprobacion) = True Then
        If MsgBox("Esta Seguro de Grabar la Información ?", vbQuestion + vbYesNo, "Grabar") = vbYes Then
            Call GuardarDatos
        End If
    End If
End Sub

Private Sub CmdImprimir_Click()
Dim ANO As String
Dim MES As String

ANO = CboAno.Text
MES = Format(CboMes.ListIndex + 1, "00")

    Call Imprimir_Libro_Inv_Bal("procCN_PLE_031700_Consultar", ANO, MES, Me.Caption)
    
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
    If TxtPagoIR3Cat.Enabled = True Then TxtPagoIR3Cat.SetFocus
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
'CboMes.ListIndex = 11
Call Carga_EstadoOPeracion(CboEOp)

Call CargarDatos("procCN_PLE_031700_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
Call Entorno

End Sub

Private Sub TxtAdiciones__KeyPress(KeyAscii As Integer)
KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        'If Trim(TxtAdiciones.Text) = "" Then
        '    MsgBox "Ingrese Adiciones", vbCritical, "Falta Ingresar"
        '    Call Selecciona_Control(TxtAdiciones)
        'Else
            Call Selecciona_Control(TxtDeducciones_)
   End If
    
End Sub

Private Sub TxtAdiciones__LostFocus()
Call Formato_2Decimales(TxtAdiciones_)
End Sub

Private Sub TxtCuentaBActivo_KeyPress(KeyAscii As Integer)
KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtCuentaBActivo.Text) = "" Then
            MsgBox "Ingrese Cuenta de Balance - Activo", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtCuentaBActivo)
        Else
            Call Selecciona_Control(TxtCuentaBPasivo)
        End If
    End If
End Sub

Private Sub TxtCuentaBPasivo_KeyPress(KeyAscii As Integer)
KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtCuentaBPasivo.Text) = "" Then
            MsgBox "Ingrese Cuenta de Balance - Pasivo", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtCuentaBPasivo)
        Else
            Call Selecciona_Control(TxtResultadoNatPerdida)
        End If
    End If

End Sub

Private Sub TxtDeducciones__KeyPress(KeyAscii As Integer)
    KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
      '  If Trim(TxtDeducciones.Text) = "" Then
      '      MsgBox "Ingrese Deducciones", vbCritical, "Falta Ingresar"
      '      Call Selecciona_Control(TxtDeducciones)
      '  Else
            CboEOp.SetFocus
      '  End If
   End If
    

End Sub

Private Sub TxtDeducciones__LostFocus()
Call Formato_2Decimales(TxtDeducciones_)
End Sub

Private Sub TxtMovEjercicioDebe_KeyPress(KeyAscii As Integer)
    KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtMovEjercicioDebe.Text) = "" Then
            MsgBox "Ingrese Movimiento del Ejercicio - Debe", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtMovEjercicioDebe)
        Else
            Call Selecciona_Control(TxtMovEjercicioHaber)
        End If
    End If

End Sub

Private Sub TxtMovEjercicioDebe_LostFocus()
    Call Formato_2Decimales(TxtMovEjercicioDebe)
    TxtSumaMayorDebe.Text = Suma_2Valores(TxtSaldoIniDebe, TxtMovEjercicioDebe)
End Sub

Private Sub TxtMovEjercicioHaber_KeyPress(KeyAscii As Integer)
    KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtMovEjercicioHaber.Text) = "" Then
            MsgBox "Ingrese Movimiento del Ejercicio - Haber", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtMovEjercicioHaber)
        Else
            Call Selecciona_Control(TxtSumaMayorDebe)
        End If
    End If

End Sub

Private Sub TxtMovEjercicioHaber_LostFocus()
    Call Formato_2Decimales(TxtMovEjercicioHaber)
    TxtSumaMayorHaber.Text = Suma_2Valores(TxtSaldoIniHaber, TxtMovEjercicioHaber)
End Sub

Private Sub TxtPagoIR3Cat_KeyPress(KeyAscii As Integer)
Dim eDescriCuenta As String
Dim ANO As String

ANO = CboAno.Text

    KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtPagoIR3Cat.Text) = "" Then
            MsgBox "Ingrese Pago Anual del Impuesto a la Renta de 3era Categoria", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtPagoIR3Cat)
        Else
            eDescriCuenta = DevuelveCampo("SELECT Des_CtaCont From CN_PLANCONTABLE where TIP_ORDEN ='D' and Ano= '" & ANO & "' And COD_CTACONT='" & Trim(TxtPagoIR3Cat.Text) & "'", cCONNECT)
            If Trim(eDescriCuenta) <> "" Then
                LblDescriCuenta.Caption = Trim(eDescriCuenta)
            Else
                MsgBox "Cuenta No Existe en el Plan Contable !!!!" & vbLf & "Verifique ......", vbCritical, "Error"
                Call Selecciona_Control(TxtPagoIR3Cat)
                Exit Sub
            End If
            Call Selecciona_Control(TxtSaldoIniDebe)
        End If
    End If
End Sub

Private Sub TxtResultadoNatGanancia_KeyPress(KeyAscii As Integer)
KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtResultadoNatGanancia.Text) = "" Then
            MsgBox "Ingrese Resultado por Naturaleza - Ganancia", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtResultadoNatGanancia)
        Else
            Call Selecciona_Control(TxtAdiciones_)
        End If
    End If

End Sub

Private Sub TxtResultadoNatGanancia_LostFocus()
Call Formato_2Decimales(TxtResultadoNatGanancia)
End Sub

Private Sub TxtResultadoNatPerdida_KeyPress(KeyAscii As Integer)
KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtResultadoNatPerdida.Text) = "" Then
            MsgBox "Ingrese Resultado por Naturaleza - Perdida", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtResultadoNatPerdida)
        Else
            Call Selecciona_Control(TxtResultadoNatGanancia)
        End If
    End If

End Sub

Private Sub TxtResultadoNatPerdida_LostFocus()
Call Formato_2Decimales(TxtResultadoNatPerdida)
End Sub

Private Sub TxtSaldoDicAcreedor_KeyPress(KeyAscii As Integer)
KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtSaldoDicAcreedor.Text) = "" Then
            MsgBox "Ingrese Saldo al 31 de Diciembre - Acreedor", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtSaldoDicAcreedor)
        Else
            Call Selecciona_Control(TxtTransfDebe)
        End If
    End If

End Sub

Private Sub TxtSaldoDicAcreedor_LostFocus()
Call Formato_2Decimales(TxtSaldoDicAcreedor)
End Sub

Private Sub TxtSaldoDicDeudor_KeyPress(KeyAscii As Integer)
KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtSaldoDicDeudor.Text) = "" Then
            MsgBox "Ingrese Saldo al 31 de Diciembre - Deudor", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtSaldoDicDeudor)
        Else
            Call Selecciona_Control(TxtSaldoDicAcreedor)
        End If
    End If
End Sub

Private Sub TxtSaldoDicDeudor_LostFocus()
Call Formato_2Decimales(TxtSaldoDicDeudor)
End Sub

Private Sub TxtSaldoIniDebe_KeyPress(KeyAscii As Integer)
    KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtSaldoIniDebe.Text) = "" Then
            MsgBox "Ingrese Saldo Inicial - Debe", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtSaldoIniDebe)
        Else
            Call Selecciona_Control(TxtSaldoIniHaber)
        End If
    End If
End Sub

Private Sub TxtSaldoIniDebe_LostFocus()
Call Formato_2Decimales(TxtSaldoIniDebe)
End Sub

Private Sub TxtSaldoIniHaber_KeyPress(KeyAscii As Integer)
    KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtSaldoIniHaber.Text) = "" Then
            MsgBox "Ingrese Saldo Inicial - Haber", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtSaldoIniHaber)
        Else
            Call Selecciona_Control(TxtMovEjercicioDebe)
        End If
    End If
End Sub

Private Sub TxtSaldoIniHaber_LostFocus()
    Call Formato_2Decimales(TxtSaldoIniHaber)
End Sub

Private Sub TxtSumaMayorDebe_KeyPress(KeyAscii As Integer)
KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtSumaMayorDebe.Text) = "" Then
            MsgBox "Ingrese Suma del Mayor - Debe", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtSumaMayorDebe)
        Else
            Call Selecciona_Control(TxtSumaMayorHaber)
        End If
    End If
End Sub

Private Sub TxtSumaMayorDebe_LostFocus()
    Call Formato_2Decimales(TxtSumaMayorDebe)
End Sub

Private Sub TxtSumaMayorHaber_KeyPress(KeyAscii As Integer)
KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtSumaMayorHaber.Text) = "" Then
            MsgBox "Ingrese Suma del Mayor - Haber", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtSumaMayorHaber)
        Else
            Call Selecciona_Control(TxtSaldoDicDeudor)
        End If
    End If
End Sub

Private Sub TxtSumaMayorHaber_LostFocus()
    Call Formato_2Decimales(TxtSumaMayorHaber)
End Sub

Private Sub TxtTransfDebe_KeyPress(KeyAscii As Integer)
KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtTransfDebe.Text) = "" Then
            MsgBox "Ingrese Transferencia y Cancelacion - Debe", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtTransfDebe)
        Else
            Call Selecciona_Control(TxtTransfHaber)
        End If
    End If

End Sub

Private Sub TxtTransfDebe_LostFocus()
    Call Formato_2Decimales(TxtTransfDebe)
End Sub

Private Sub TxtTransfHaber_KeyPress(KeyAscii As Integer)
KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtTransfHaber.Text) = "" Then
            MsgBox "Ingrese Transferencia y Cancelacion - Haber", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtTransfHaber)
        Else
            Call Selecciona_Control(TxtCuentaBActivo)
        End If
    End If

End Sub

Private Sub TxtTransfHbaber_LostFocus()
Call Formato_2Decimales(TxtTransfHbaber)
End Sub

Private Function GuardarDatos() As Boolean
    On Error GoTo SALTO_ERROR
    
    Dim Pago_Anual_IR3CAT As String
    Dim Saldo_Ini_Debe As String
    Dim Saldo_Ini_Haber As String
    Dim Movi_Periodo_Debe As Double
    Dim Movi_Periodo_Haber As Double
    Dim Sumas_Mayor_Debe As Double
    Dim Sumas_Mayor_Haber As Double
    Dim Saldo_31Dic_Deudor As Double
    Dim Saldo_31Dic_Acreedor As Double
    Dim Transf_Cancel_Debe As Double
    Dim Transf_Cancel_Haber As Double
    Dim Cta_Balance_Activo As Double
    Dim Cta_Balance_Pasivo As Double
    Dim Resul_Naturaleza_Perdida As Double
    Dim Resul_Naturaleza_Ganancia As Double
    Dim Adiciones As Double
    Dim Deducciones As Double
    Dim EstadoOP As String
        
        
    Pago_Anual_IR3CAT = CDbl(TxtPagoIR3Cat.Text)
    Saldo_Ini_Debe = CDbl(TxtSaldoIniDebe.Text)
    Saldo_Ini_Haber = CDbl(TxtSaldoIniHaber.Text)
    Movi_Periodo_Debe = CDbl(TxtMovEjercicioDebe.Text)
    Movi_Periodo_Haber = CDbl(TxtMovEjercicioHaber.Text)
    Sumas_Mayor_Debe = CDbl(TxtSumaMayorDebe.Text)
    Sumas_Mayor_Haber = CDbl(TxtSumaMayorHaber.Text)
    Saldo_31Dic_Deudor = CDbl(TxtSaldoDicDeudor.Text)
    Saldo_31Dic_Acreedor = CDbl(TxtSaldoDicAcreedor.Text)
    Transf_Cancel_Debe = CDbl(TxtTransfDebe.Text)
    Transf_Cancel_Haber = CDbl(TxtTransfHaber.Text)
    Cta_Balance_Activo = CDbl(TxtCuentaBActivo.Text)
    Cta_Balance_Pasivo = CDbl(TxtCuentaBPasivo.Text)
    Resul_Naturaleza_Perdida = CDbl(TxtResultadoNatPerdida.Text)
    Resul_Naturaleza_Ganancia = CDbl(TxtResultadoNatGanancia.Text)
    If Trim(TxtAdiciones_.Text) = "" Then TxtAdiciones_.Text = 0
    Adiciones = CDbl(TxtAdiciones_.Text)
    If Trim(TxtDeducciones_.Text) = "" Then TxtDeducciones_.Text = 0
    Deducciones = CDbl(TxtDeducciones_.Text)
        
    EstadoOP = Left(CboEOp.Text, InStr(CboEOp.Text, " ") - 1)
                                                                    
            
    strSQL = "EXEC procCN_PLE_031700_Grabar '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "', '" & Pago_Anual_IR3CAT & "','" & Saldo_Ini_Debe & "','" & Saldo_Ini_Haber & "','" & Movi_Periodo_Debe & "','" & Movi_Periodo_Haber & "','" & Sumas_Mayor_Debe & "','" & Sumas_Mayor_Haber & "','" & Saldo_31Dic_Deudor & "','" & Saldo_31Dic_Acreedor & "','" & Transf_Cancel_Debe & "','" & Transf_Cancel_Haber & "','" & Cta_Balance_Activo & "','" & Cta_Balance_Pasivo & "','" & Resul_Naturaleza_Perdida & "','" & Resul_Naturaleza_Ganancia & "','" & Adiciones & "','" & Deducciones & "','" & EstadoOP & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    GuardarDatos = True
    
    Call CargarDatos("procCN_PLE_031700_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
    Call Entorno
    Call Limpiar(Frm031700BalanceComprobacion)

    If CboAno.Enabled = True Then CboAno.SetFocus
    Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    GuardarDatos = False
End Function

Private Function EliminarRegistro() As Boolean
    On Error GoTo SALTO_ERROR
                        
    Dim Pago_Anual_IR3CAT As String
                
    Pago_Anual_IR3CAT = Trim(TxtPagoIR3Cat.Text)
            
    strSQL = "EXEC procCN_PLE_031700_ELIMINAR '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "', '" & Pago_Anual_IR3CAT & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    EliminarRegistro = True
    
    Call CargarDatos("procCN_PLE_031700_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
    Call Entorno
    Call Limpiar(Frm031700BalanceComprobacion)

      Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    EliminarRegistro = False
End Function

Public Sub Mostrar_Datos_Grilla()
    With DatosDetalle
                                                                               
            'TxtPorceTotaParticipacion.Text = Format(.Value(.Columns("Porce_Total_Acciones").Index), "###,###.#######0")
                                                                                                                            
            TxtPagoIR3Cat.Text = .Value(.Columns("CuentaContable").Index)
            LblDescriCuenta.Caption = .Value(.Columns("DescriCuenta").Index)
            TxtSaldoIniDebe.Text = .Value(.Columns("Saldo_Ini_Debe").Index)
            TxtSaldoIniHaber.Text = .Value(.Columns("Saldo_Ini_Haber").Index)
            TxtMovEjercicioDebe.Text = .Value(.Columns("Movi_Periodo_Debe").Index)
            TxtMovEjercicioHaber.Text = .Value(.Columns("Movi_Periodo_Haber").Index)
            TxtSumaMayorDebe.Text = .Value(.Columns("Sumas_Mayor_Debe").Index)
            TxtSumaMayorHaber.Text = .Value(.Columns("Sumas_Mayor_Haber").Index)
            TxtSaldoDicDeudor.Text = .Value(.Columns("Saldo_31Dic_Deudor").Index)
            TxtSaldoDicAcreedor.Text = .Value(.Columns("Saldo_31Dic_Acreedor").Index)
            TxtTransfDebe.Text = .Value(.Columns("Transf_Cancel_Debe").Index)
            TxtTransfHaber.Text = .Value(.Columns("Transf_Cancel_Haber").Index)
            TxtCuentaBActivo.Text = .Value(.Columns("Cta_Balance_Activo").Index)
            TxtCuentaBPasivo.Text = .Value(.Columns("Cta_Balance_Pasivo").Index)
            TxtResultadoNatPerdida.Text = .Value(.Columns("Resul_Naturaleza_Perdida").Index)
            TxtResultadoNatGanancia.Text = .Value(.Columns("Resul_Naturaleza_Ganancia").Index)
            TxtAdiciones_.Text = .Value(.Columns("Adiciones").Index)
            TxtDeducciones_.Text = .Value(.Columns("Deducciones").Index)
            Call Buscar_Dato_Combo(1, CboEOp, .Value(.Columns("Est_Operacion").Index))
    End With
            
End Sub

Public Sub Entorno()
    With DatosDetalle
            .Columns("Ano").Width = 500
            .Columns("Ano").Caption = "Ano"
            
            .Columns("Mes").Width = 500
            .Columns("Mes").Caption = "Mes"
            
           .Columns("CuentaContable").Width = 1200
           .Columns("CuentaContable").Caption = "CuentaContable"
           
           .Columns("DescriCuenta").Width = 1200
           .Columns("DescriCuenta").Caption = "Descri. Cuenta"
           
           .Columns("Saldo_Ini_Debe").Width = 1200
           .Columns("Saldo_Ini_Debe").Caption = "Saldo Inicial Debe"
           .Columns("Saldo_Ini_Debe").TextAlignment = jgexAlignRight
            
           .Columns("Saldo_Ini_Haber").Width = 1200
           .Columns("Saldo_Ini_Haber").Caption = "Saldo Inicial Haber"
           .Columns("Saldo_Ini_Haber").TextAlignment = jgexAlignRight
           
           .Columns("Movi_Periodo_Debe").Width = 1200
           .Columns("Movi_Periodo_Debe").Caption = "Movi. Periodo Debe"
           .Columns("Movi_Periodo_Debe").TextAlignment = jgexAlignRight
           
           .Columns("Movi_Periodo_Haber").Width = 1200
           .Columns("Movi_Periodo_Haber").Caption = "Movi. Periodo Haber"
           .Columns("Movi_Periodo_Haber").TextAlignment = jgexAlignRight
            
           .Columns("Sumas_Mayor_Debe").Width = 1200
           .Columns("Sumas_Mayor_Debe").Caption = "Sumas Mayor Debe"
           .Columns("Sumas_Mayor_Debe").TextAlignment = jgexAlignRight
           
           .Columns("Sumas_Mayor_Haber").Width = 1200
           .Columns("Sumas_Mayor_Haber").Caption = "Sumas Mayor Haber"
           .Columns("Sumas_Mayor_Haber").TextAlignment = jgexAlignRight
           
           .Columns("Saldo_31Dic_Deudor").Width = 1200
           .Columns("Saldo_31Dic_Deudor").Caption = "Saldo 31Dic. Deudor"
           .Columns("Saldo_31Dic_Deudor").TextAlignment = jgexAlignRight
           
           .Columns("Saldo_31Dic_Acreedor").Width = 1200
           .Columns("Saldo_31Dic_Acreedor").Caption = "Saldo 31Dic. Acreedor"
           .Columns("Saldo_31Dic_Acreedor").TextAlignment = jgexAlignRight
           
           .Columns("Transf_Cancel_Debe").Width = 1200
           .Columns("Transf_Cancel_Debe").Caption = "Transf. Cancel. Debe"
           .Columns("Transf_Cancel_Debe").TextAlignment = jgexAlignRight
           
           .Columns("Transf_Cancel_Haber").Width = 1200
           .Columns("Transf_Cancel_Haber").Caption = "Transf. Cancel. Haber"
           .Columns("Transf_Cancel_Haber").TextAlignment = jgexAlignRight
           
           .Columns("Cta_Balance_Activo").Width = 1200
           .Columns("Cta_Balance_Activo").Caption = "Cta. Balance Activo"
           .Columns("Cta_Balance_Activo").TextAlignment = jgexAlignRight
           
           .Columns("Cta_Balance_Pasivo").Width = 1200
           .Columns("Cta_Balance_Pasivo").Caption = "Cta. Balance Pasivo"
           .Columns("Cta_Balance_Pasivo").TextAlignment = jgexAlignRight
           
           .Columns("Resul_Naturaleza_Perdida").Width = 1200
           .Columns("Resul_Naturaleza_Perdida").Caption = "Resul. Naturaleza Perdida"
           .Columns("Resul_Naturaleza_Perdida").TextAlignment = jgexAlignRight
           
           .Columns("Resul_Naturaleza_Ganancia").Width = 1200
           .Columns("Resul_Naturaleza_Ganancia").Caption = "Resul. Naturaleza Ganancia"
           .Columns("Resul_Naturaleza_Ganancia").TextAlignment = jgexAlignRight
           
           .Columns("Adiciones").Width = 1200
           .Columns("Adiciones").Caption = "Adiciones"
           .Columns("Adiciones").TextAlignment = jgexAlignRight
           
           .Columns("Deducciones").Width = 1200
           .Columns("Deducciones").Caption = "Deducciones"
           .Columns("Deducciones").TextAlignment = jgexAlignRight
                                          
           .Columns("Est_Operacion").Width = 500
           .Columns("Est_Operacion").Caption = "EO"
           .Columns("DescriEO").Width = 1400
           .Columns("DescriEO").Caption = "Estado Operación"
    End With
End Sub


Public Sub Imprimir_Libro317(ByVal Anno As String, ByVal Ttrabajador As String)

Dim sSQL As String
Dim F As Integer
    
Dim ObjExcel As Object
Dim Libro As Object
Dim Hoja As Object
Dim NombreHoja As String

Dim i As Double

Dim Sql As String
Dim ObjField As Variant
Dim Var As String

Dim Rango As String
Dim Valor As Double

Dim Rango2 As String
Dim Valor2 As Double

Dim Rango3 As String
Dim Valor3 As Double
Dim Rango4 As String
Dim Valor4 As Double
Dim Rango5 As String
Dim Valor5 As Double
Dim codigos As String

    codigos = conceptosSelc
    
    If Trim(codigos) = "" Then
        Call MsgBox("Selecione los trabajadores", vbInformation, "Mensaje")
        Exit Sub
    End If
       

    Set Libro = Nothing
    'Crear el Objeto para abrir archivos EXCEL
    Set ObjExcel = CreateObject("Excel.Application")
    ObjExcel.Visible = False
            
    'Creamos un nuevo libro
    Set Libro = ObjExcel.Workbooks.Add
    Set Hoja = Libro.Sheets(1)
    Libro.Sheets(1).Select
    Libro.Sheets(1).Name = "Hoja1" 'NombreHoja
            
    sSQL = "Exec rh_muestra_retencion_quinta_categoria_Reporte '" & Anno & "','" & Ttrabajador & "','" & codigos & "'"
    Set eRs = CargarRecordSetDesconectado(sSQL, cCONNECT)
    With Hoja
            
        .cells.Clear
        '°° Ancho de Columnas
        '*ObjExcel.Columns("A").ColumnWidth = 77.71 '83.29
        ObjExcel.Columns("A").ColumnWidth = 19.43
        ObjExcel.Columns("B").ColumnWidth = 8.57
        ObjExcel.Columns("C").ColumnWidth = 50.43
        ObjExcel.Columns("D").ColumnWidth = 7.14
        ObjExcel.Columns("E").ColumnWidth = 9.57
        ObjExcel.Columns("F").ColumnWidth = 17.86
            'formatos
            'ObjExcel.Columns("A:E").NumberFormat = "@"
            'ObjExcel.Columns("F:F").NumberFormat = "#,##0"
            '.Cells(I, 1).Font.Size = 14                            ' tamaño de letra
            ObjExcel.Range("A1:F5000").Font.Size = "11"                ' Tamaño de Letra
            ObjExcel.Range("A1:F5000").Font.Name = "Arial"             ' Tipo de Letra
            'ObjExcel.Range("A2:A2").Font.fontStyle = "Negrita"      ' Estilo de la Letra
            
              eRs.MoveLast
              eRs.MoveFirst
              
             ObjExcel.Columns(6).Select
             'ObjExcel.selection.NumberFormat = "#,##0.00"
             ObjExcel.Selection.NumberFormat = "_ $ * #,##0.00_ ;_ $ * -#,##0.00_ ;_ $ * ""-""??_ ;_ @_ "
             
            'ObjExcel.WindowState = xlMinimized 'xlMinimized
            ObjExcel.DisplayAlerts = False
            
            'ObjExcel.WindowState = xlMinimized
            'windows(1).DisplayHeadings = False
            'ObjExcel.DisplayGridlines = False
            
            
        Do While Not eRs.EOF
             'Parte 1 CABECERA 1
                                          
             .cells(1 + i, 1) = eRs!TITULO    '2
             Valor = 1 + i
             Rango = "A" + Trim(Str(Valor)) + ":A" + Trim(Str(Valor))
             ObjExcel.Range(Rango).HorizontalAlignment = xlCenter
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
             ObjExcel.Range(Rango).Font.Size = "14"
             
             
             Rango2 = "A" + Trim(Str(Valor)) + ":F" + Trim(Str(Valor))
             ObjExcel.Range(Rango2).Select
             ObjExcel.Selection.MergeCells = True
             
                                       
             Valor = 2 + i                   '3
             Rango = "A" + Trim(Str(Valor)) + ":A" + Trim(Str(Valor))
             ObjExcel.Range(Rango).HorizontalAlignment = xlCenter
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
             .cells(2 + i, 1) = eRs!Titulo1
             
             Rango2 = "A" + Trim(Str(Valor)) + ":F" + Trim(Str(Valor))
             ObjExcel.Range(Rango2).Select
             ObjExcel.Selection.MergeCells = True
             
             
             Valor = 3 + i                    '4
             Rango = "A" + Trim(Str(Valor)) + ":A" + Trim(Str(Valor))
             ObjExcel.Range(Rango).HorizontalAlignment = xlCenter
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
             .cells(3 + i, 1) = eRs!Titulo2
             
             Rango2 = "A" + Trim(Str(Valor)) + ":F" + Trim(Str(Valor))
             ObjExcel.Range(Rango2).Select
             ObjExcel.Selection.MergeCells = True
         
             'Parte 2 SEGUNDO PARRAFO DE CABECERA
             Valor2 = 6 + i
             Rango2 = "A" + Trim(Str(Valor2)) + ":F" + Trim(Str(Valor2))
             ObjExcel.Range(Rango2).Select
             ObjExcel.Selection.MergeCells = True
             ObjExcel.Selection.HorizontalAlignment = xlDistributed
             .cells(6 + i, 1) = eRs!Subtitu1    '7
             
             Valor2 = 7 + i
             Rango2 = "A" + Trim(Str(Valor2)) + ":F" + Trim(Str(Valor2))
             ObjExcel.Range(Rango2).Select
             ObjExcel.Selection.MergeCells = True
             ObjExcel.Selection.HorizontalAlignment = xlDistributed
             .cells(7 + i, 1) = eRs!Subtitu2    '8
             
             Valor2 = 8 + i
             Rango2 = "A" + Trim(Str(Valor2)) + ":F" + Trim(Str(Valor2))
             ObjExcel.Range(Rango2).Select
             ObjExcel.Selection.MergeCells = True
             .cells(8 + i, 1) = eRs!Subtitu3    '9
             
            'Parte 3 TITULO DEL TERCER PARRAFO DE CABECERA
             Valor2 = 10 + i
             Rango2 = "A" + Trim(Str(Valor2)) + ":F" + Trim(Str(Valor2))
             ObjExcel.Range(Rango2).Select
             ObjExcel.Selection.MergeCells = True
             Valor = 10 + i                     '11
             Rango = "A" + Trim(Str(Valor)) + ":A" + Trim(Str(Valor))
             ObjExcel.Range(Rango).HorizontalAlignment = xlCenter
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
             ObjExcel.Range(Rango).Font.Underline = True
            .cells(10 + i, 1) = Trim(eRs!Certifica_txt)
            
                    'TERCER PARRAFO DE CABECERA
             Valor2 = 12 + i
             Rango2 = "A" + Trim(Str(Valor2)) + ":B" + Trim(Str(Valor2))
             ObjExcel.Range(Rango2).Select
             ObjExcel.Selection.MergeCells = True
            .cells(12 + i, 1) = eRs!Certifica_txt1      '13
            
            Rango3 = "C" + Trim(Str(Valor2)) + ":C" + Trim(Str(Valor2))
            ObjExcel.Range(Rango3).Font.fontStyle = "Negrita"
            .cells(12 + i, 3) = eRs!NomTrabajador       '13
            .cells(12 + i, 4) = eRs!Certifica_txt1B     '13
            
            Rango3 = "E" + Trim(Str(Valor2)) + ":E" + Trim(Str(Valor2))
            ObjExcel.Range(Rango3).Font.fontStyle = "Negrita"
            .cells(12 + i, 5) = eRs!nro_docide          '13
            .cells(12 + i, 6) = eRs!Certifica_txt1C     '13
            
            
             Valor2 = 13 + i
             '*Rango2 = "A" + Trim(Str(Valor2)) + ":B" + Trim(Str(Valor2))
             '*ObjExcel.Range(Rango2).Select
             '*ObjExcel.Selection.MergeCells = True
            .cells(13 + i, 1) = eRs!Certifica_txt2      '14
            
            
            Rango3 = "B" + Trim(Str(Valor2)) + ":B" + Trim(Str(Valor2))
            ObjExcel.Range(Rango3).Font.fontStyle = "Negrita"
            ObjExcel.Range(Rango3).HorizontalAlignment = xlRight
            .cells(13 + i, 2) = "'" & Format(eRs!ImpTotalRetenido, "#,##0.00") '14
             
             Rango2 = "C" + Trim(Str(Valor2)) + ":F" + Trim(Str(Valor2))
             ObjExcel.Range(Rango2).Select
             ObjExcel.Selection.MergeCells = True
            .cells(13 + i, 3) = eRs!Certifica_txt2B      '14
            
             Valor2 = 14 + i
             Rango2 = "A" + Trim(Str(Valor2)) + ":F" + Trim(Str(Valor2))
             ObjExcel.Range(Rango2).Select
             ObjExcel.Selection.MergeCells = True
            .cells(14 + i, 1) = eRs!Certifica_txt3      '15
            
            'Parte 4 CUERPO RENTA BRUTA
             Valor = 16 + i                             '17
             Rango = "A" + Trim(Str(Valor)) + ":A" + Trim(Str(Valor))
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
            .cells(16 + i, 1) = eRs!RentaBruta_txt
            
            .cells(17 + i, 1) = eRs!RentaBruta_txt1     '18
            .cells(17 + i, 6) = eRs!Sueldos
             
            .cells(18 + i, 1) = eRs!RentaBruta_txt2     '19
            .cells(18 + i, 6) = eRs!PartiUtil
                                    
            .cells(19 + i, 1) = eRs!RentaBruta_txt3    '20
            .cells(19 + i, 6) = eRs!IngIndependiente
                ' RENTA BRUTA
            .cells(21 + i, 1) = eRs!TotalRentaBruta_txt '23
            .cells(21 + i, 6) = eRs!TotalRentBruta
            
            
            'Parte 5   DEDUCCIÓN
             Valor = 23 + i                             '25
             Rango = "A" + Trim(Str(Valor)) + ":A" + Trim(Str(Valor))
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
            .cells(23 + i, 1) = eRs!Deduccion_txt
            
            .cells(24 + i, 1) = eRs!UIT_txt             '26
            .cells(24 + i, 6) = eRs!DeducRentaQuinta
            
            'Parte 6 RENTA NETA
             Valor = 26 + i                             '28
             Rango = "A" + Trim(Str(Valor)) + ":A" + Trim(Str(Valor))
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
             .cells(26 + i, 1) = eRs!RentaNeta_txt
             .cells(26 + i, 6) = eRs!RentaNeta
             
            'Parte 7 IMPUESTO A LA RENTA
             Valor = 28 + i                            '30
             Rango = "A" + Trim(Str(Valor)) + ":A" + Trim(Str(Valor))
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
            .cells(28 + i, 1) = eRs!ImpuestoRenta_txt
            
            Rango = "F" + Trim(Str(Valor)) + ":F" + Trim(Str(Valor))
            ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
            .cells(28 + i, 6) = eRs!ImpRenta
            
            '°°°° 5 UIT 8%
            .cells(29 + i, 1) = eRs!condicion1_txt    '31
            .cells(29 + i, 6) = eRs!ImpuestoUIT1
            
            '°°°° 20 UIT 14%
            .cells(30 + i, 1) = eRs!condicion2_txt    '32
            .cells(30 + i, 6) = eRs!ImpuestoUIT2
            
            '°°°° 35 UIT 17%
            .cells(31 + i, 1) = eRs!condicion3_txt    '33
            .cells(31 + i, 6) = eRs!ImpuestoUIT3
            
            '°°°° 45 UIT 20%
            .cells(32 + i, 1) = eRs!condicion4_txt    '34
            .cells(32 + i, 6) = eRs!ImpuestoUIT4
            
            '°°°° 45 UIT 30%
            .cells(33 + i, 1) = eRs!condicion5_txt    '35
            .cells(33 + i, 6) = eRs!ImpuestoUIT5
            
            'Parte 8 CREDITOS CONTRA EL IMPUESTO
             Valor = 35 + i                                   '37
             Rango = "A" + Trim(Str(Valor)) + ":A" + Trim(Str(Valor))
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
            .cells(35 + i, 1) = eRs!CreditoContraImp_txt        '37
            .cells(36 + i, 1) = eRs!CreditoContraImp2_txt       '38
            .cells(37 + i, 1) = eRs!CreditoContraImp3_txt       '39
            .cells(38 + i, 1) = eRs!CreditoContraImp4_txt       '40
            
            'Parte 9 IMPUESTO TOTAL RETENIDO
             Valor = 40 + i                                     '42
             Rango = "A" + Trim(Str(Valor)) + ":A" + Trim(Str(Valor))
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
            .cells(40 + i, 1) = eRs!Impuesto_txt
            .cells(40 + i, 6) = eRs!ImpTotalRetenido
            
            'Parte 10 FECHA
            .cells(43 + i, 1) = eRs!Fecha_txt                  '45
                ' FIRMAS
             Valor = 49 + i                                     '52
             Rango = "A" + Trim(Str(Valor)) + ":A" + Trim(Str(Valor))
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
            .cells(49 + i, 1) = eRs!Departamento_txt
             Valor = 49 + i
             Rango = "F" + Trim(Str(Valor)) + ":F" + Trim(Str(Valor))
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
            .cells(49 + i, 6) = eRs!trabajador_txt
            
             i = i + 52   '58
             eRs.MoveNext
        Loop
                                
    End With
    ObjExcel.ActiveWindow.Zoom = 90
    ObjExcel.Range("A1:A1").Select

    ObjExcel.Visible = True

    MsgBox ("Reporte Generado Satisfactoriamente")

End Sub

Public Sub Imprimir_Libro_Inv_Bal(ByVal Procedimiento As String, ByVal ANO As String, ByVal MES As String, ByVal NomLibro As String)
    Dim sSQL As String
    
    Dim F As Integer
    
    Dim ObjExcel As Object
    Dim Libro As Object
    Dim Hoja As Object
    Dim NombreHoja As String

    Dim aux As String
    Dim i As Long
    Dim j As Long
    Dim Sql As String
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
    Set Libro = ObjExcel.Workbooks.Add
    Set Hoja = Libro.Sheets(1)
    Libro.Sheets(1).Select
    Libro.Sheets(1).Name = "Hoja1" 'NombreHoja
    
    
    ''° sSQL = "Exec procCN_PLE_031700_Consultar '" & eNumCorre & "'"
    sSQL = Procedimiento & " '" & ANO & "','" & MES & "'"

    Set eRs = CargarRecordSetDesconectado(sSQL, cCONNECT)
    With Hoja
        .cells.Clear
        
        .cells.Clear
        '°° Ancho de Columnas
        ObjExcel.Columns("A").ColumnWidth = 5.71
        ObjExcel.Columns("B").ColumnWidth = 5.71
        ObjExcel.Columns("C").ColumnWidth = 16.29
        ObjExcel.Columns("D").ColumnWidth = 35.14
        ObjExcel.Columns("E").ColumnWidth = 25
        ObjExcel.Columns("F").ColumnWidth = 25
        ObjExcel.Columns("G").ColumnWidth = 25
        ObjExcel.Columns("H").ColumnWidth = 25
        ObjExcel.Columns("I").ColumnWidth = 25
        ObjExcel.Columns("J").ColumnWidth = 25
        ObjExcel.Columns("K").ColumnWidth = 25
        ObjExcel.Columns("L").ColumnWidth = 27.43
        ObjExcel.Columns("M").ColumnWidth = 25
        ObjExcel.Columns("N").ColumnWidth = 25
        ObjExcel.Columns("O").ColumnWidth = 25
        ObjExcel.Columns("P").ColumnWidth = 25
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
                    If i > 3 Then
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
            For Colu = 1 To 16
                sColu = DevuelveLetra(4 + Colu)
                Var = Trim(sColu) + Trim(Str(5)) & ":" & Trim(sColu) + Trim(Str(CInt(F)))
                .cells(F + 1, 4 + Colu).Formula = "=SUM(" & Trim(Var) & ")"
                .cells(F + 1, 4 + Colu).Interior.ColorIndex = 19
            Next Colu
            
                    sColu = DevuelveLetra(5)
                    sColuf = DevuelveLetra(5 + 15)
                    Rango = Trim(sColu) + Trim(Str(CInt(F + 1))) & ":" & Trim(sColuf) + Trim(Str(CInt(F + 1)))
                    'ObjExcel.Range("F588:I588").Select
                    ObjExcel.Range(Rango).Select
                    'ObjExcel.Range(Rango).Select
                    ObjExcel.Selection.NumberFormat = "#,##0.00"
    
                    sColu = DevuelveLetra(5)
                    Var = sColu & CInt(F + 1) & ":" & L1 + CStr(CInt(F + 1))
                    ObjExcel.Range(Var).Borders(1).LineStyle = 1
                    ObjExcel.Range(Var).Borders(2).LineStyle = 1
                    ObjExcel.Range(Var).Borders(8).LineStyle = 1
                    ObjExcel.Range(Var).Borders(9).LineStyle = 1
                    
        
            
    End With

    MsgBox ("Reporte Generado Satisfactoriamente")
    
End If
End Sub

