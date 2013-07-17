VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form Frm031601SaldoCuenta50 
   Caption         =   "3.16.1 DETALLE DEL SALDO DE LA CUENTA 50 - CAPITAL  (PCGR Y PCGE)"
   ClientHeight    =   8295
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   13770
   LinkTopic       =   "Form1"
   ScaleHeight     =   8295
   ScaleWidth      =   13770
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
      Height          =   660
      Left            =   4605
      TabIndex        =   21
      Top             =   7575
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
      Left            =   7170
      TabIndex        =   16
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
      Height          =   600
      Left            =   2925
      TabIndex        =   15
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
      Height          =   600
      Left            =   1215
      TabIndex        =   14
      Top             =   7635
      Width           =   1485
   End
   Begin VB.Frame Frame1 
      Height          =   960
      Left            =   120
      TabIndex        =   0
      Top             =   15
      Width           =   13530
      Begin VB.ComboBox CboMes 
         Height          =   315
         Left            =   4770
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   360
         Width           =   1620
      End
      Begin VB.ComboBox CboAno 
         Height          =   315
         Left            =   2970
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   360
         Width           =   1140
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mes :"
         Height          =   195
         Left            =   4335
         TabIndex        =   4
         Top             =   420
         Width           =   390
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Año :"
         Height          =   195
         Left            =   2505
         TabIndex        =   3
         Top             =   420
         Width           =   375
      End
   End
   Begin VB.Frame Frame2 
      Height          =   2550
      Left            =   120
      TabIndex        =   5
      Top             =   870
      Width           =   13530
      Begin VB.TextBox TxtNumAccionesPagadas 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   3405
         MaxLength       =   16
         TabIndex        =   20
         Top             =   1425
         Width           =   2400
      End
      Begin VB.TextBox TxtNumAccionesSuscritas 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   3405
         MaxLength       =   16
         TabIndex        =   19
         Top             =   1050
         Width           =   2400
      End
      Begin VB.TextBox TxtImporteCapSocial 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   3405
         MaxLength       =   16
         TabIndex        =   8
         Top             =   270
         Width           =   2400
      End
      Begin VB.TextBox TxtValorNominalAccion 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   3405
         MaxLength       =   80
         TabIndex        =   7
         Top             =   660
         Width           =   2400
      End
      Begin VB.ComboBox CboEOp 
         Height          =   315
         Left            =   3405
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   1830
         Width           =   8130
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Número de Acciones - Sociales Suscritas :"
         Height          =   195
         Left            =   270
         TabIndex        =   13
         Top             =   1125
         Width           =   3000
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Importe Capital Social :"
         Height          =   195
         Left            =   1650
         TabIndex        =   12
         Top             =   330
         Width           =   1620
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Valor Nominal por Acción :"
         Height          =   195
         Left            =   1395
         TabIndex        =   11
         Top             =   720
         Width           =   1875
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Número de Acciones - Sociales Pagadas :"
         Height          =   195
         Left            =   285
         TabIndex        =   10
         Top             =   1485
         Width           =   2985
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         Caption         =   "Estado Operacion :"
         Height          =   195
         Left            =   1905
         TabIndex        =   9
         Top             =   1860
         Width           =   1365
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00404040&
      Height          =   4935
      Left            =   120
      TabIndex        =   17
      Top             =   2610
      Width           =   13530
      Begin GridEX20.GridEX DatosDetalle 
         Height          =   4335
         Left            =   75
         TabIndex        =   18
         Top             =   360
         Width           =   13335
         _ExtentX        =   23521
         _ExtentY        =   7646
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "FrmSaldoCuenta50.frx":0000
         Column(2)       =   "FrmSaldoCuenta50.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "FrmSaldoCuenta50.frx":016C
         FormatStyle(2)  =   "FrmSaldoCuenta50.frx":02A4
         FormatStyle(3)  =   "FrmSaldoCuenta50.frx":0354
         FormatStyle(4)  =   "FrmSaldoCuenta50.frx":0408
         FormatStyle(5)  =   "FrmSaldoCuenta50.frx":04E0
         FormatStyle(6)  =   "FrmSaldoCuenta50.frx":0598
         ImageCount      =   0
         PrinterProperties=   "FrmSaldoCuenta50.frx":0678
      End
   End
End
Attribute VB_Name = "Frm031601SaldoCuenta50"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CboEOp_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        CmdGrabar.SetFocus
    End If
End Sub

Private Sub CboMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Selecciona_Control(TxtImporteCapSocial)
End If
End Sub

Private Sub CmdEliminar_Click()

   If ValidandoTextBox(Frm031601SaldoCuenta50) = True Then

            If MsgBox("Esta Seguro de Eliminar el Registro ?", vbQuestion + vbYesNo, "Eliminar") = vbYes Then
                Call EliminarRegistro
            End If
    End If
End Sub

Private Sub CmdGrabar_Click()
    If ValidandoTextBox(Frm031601SaldoCuenta50) = True Then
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

Call Exportar_Excel("procCN_PLE_031601_Consultar", Ano, MES, Me.Caption)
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
    TxtImporteCapSocial.SetFocus
Else
    DatosDetalle.Enabled = False
    Frame1.BackColor = &H8000000F
End If
End Sub
Private Sub CboAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    CboMes.SetFocus
End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Selecciona_Control(TxtImporteCapSocial)
End If
End Sub

Private Sub Form_Load()
Call Anno(CboAno)
Call Mes_Anno(CboMes)
If eIndiceMes >= 0 Then CboMes.ListIndex = eIndiceMes
If Trim(eAno) <> "" Then CboAno.Text = eAno
Call Carga_EstadoOPeracion(CboEOp)
Call CargarDatos("procCN_PLE_031601_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
Call Entorno

End Sub

Private Sub TxtImporteCapSocial_KeyPress(KeyAscii As Integer)
    KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtImporteCapSocial.Text) = "" Then
            MsgBox "Ingrese Información de Importe de Capital Social", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtImporteCapSocial)
        Else
            Call Selecciona_Control(TxtValorNominalAccion)
        End If
    End If
End Sub

Private Sub TxtImporteCapSocial_LostFocus()
TxtImporteCapSocial.Text = Format(TxtImporteCapSocial.Text, "###,###.#0")
End Sub

Private Sub TxtNumAccionesPagadas_KeyPress(KeyAscii As Integer)
KeyAscii = Numeros(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtNumAccionesPagadas.Text) = "" Then
            MsgBox "Ingrese Número de Acciones - Sociales Pagadas", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtNumAccionesPagadas)
        Else
            CboEOp.SetFocus
        End If
    End If
End Sub

Private Sub TxtNumAccionesPagadas_LostFocus()
TxtNumAccionesPagadas.Text = Format(TxtNumAccionesPagadas, "###,###.#0")
End Sub

Private Sub TxtNumAccionesSuscritas_KeyPress(KeyAscii As Integer)
KeyAscii = Numeros(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtNumAccionesSuscritas.Text) = "" Then
            MsgBox "Ingrese Número de Acciones - Sociales Suscritas", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtNumAccionesSuscritas)
        Else
            Call Selecciona_Control(TxtNumAccionesPagadas)
        End If
    End If
End Sub

Private Sub TxtNumAccionesSuscritas_LostFocus()
TxtNumAccionesSuscritas.Text = Format(TxtNumAccionesSuscritas, "###,###.#0")
End Sub

Private Sub TxtValorNominalAccion_KeyPress(KeyAscii As Integer)
KeyAscii = Numeros(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtValorNominalAccion.Text) = "" Then
            MsgBox "Ingrese Valor Nominal por Acción", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtValorNominalAccion)
        Else
            Call Selecciona_Control(TxtNumAccionesSuscritas)
        End If
    End If
End Sub
Private Function GuardarDatos() As Boolean
    On Error GoTo SALTO_ERROR
    Dim Imp_Capital_Periodo As Double
    Dim Valor_Nominal_Accion As Double
    Dim Num_Acciones_Suscritas As Double
    Dim Num_Acciones_Pagadas As Double
    Dim Est_Operacion As Double
    
    Imp_Capital_Periodo = CDbl(TxtImporteCapSocial.Text)
    Valor_Nominal_Accion = CDbl(TxtValorNominalAccion.Text)
    Num_Acciones_Suscritas = CDbl(TxtNumAccionesSuscritas.Text)
    Num_Acciones_Pagadas = CDbl(TxtNumAccionesPagadas.Text)
    
    EstadoOP = Left(CboEOp.Text, InStr(CboEOp.Text, " ") - 1)
        
    strSQL = "EXEC procCN_PLE_031601_Grabar '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "', '" & Imp_Capital_Periodo & "','" & Valor_Nominal_Accion & "','" & Num_Acciones_Suscritas & "','" & Num_Acciones_Pagadas & "','" & EstadoOP & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    GuardarDatos = True
    
    Call CargarDatos("procCN_PLE_031601_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
    Call Entorno
    Call Limpiar(Frm031601SaldoCuenta50)

    If CboAno.Enabled = True Then CboAno.SetFocus
    Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    GuardarDatos = False
End Function

Private Function EliminarRegistro() As Boolean
    On Error GoTo SALTO_ERROR
                                          
    strSQL = "EXEC procCN_PLE_031601_ELIMINAR '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    EliminarRegistro = True
    
    Call CargarDatos("procCN_PLE_031601_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
    Call Entorno
    Call Limpiar(Frm031601SaldoCuenta50)

      Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    EliminarRegistro = False
End Function



Public Sub Entorno()
    With DatosDetalle
            .Columns("Ano").Width = 500
            .Columns("Ano").Caption = "Ano"
            
            .Columns("Mes").Width = 500
            .Columns("Mes").Caption = "Mes"
                                              
            .Columns("Imp_Capital_Periodo").Width = 1500
            .Columns("Imp_Capital_Periodo").Caption = "Imp. Capital Periodo"
            .Columns("Imp_Capital_Periodo").TextAlignment = jgexAlignRight
                                 
            .Columns("Valor_Nominal_Accion").Width = 1600
            .Columns("Valor_Nominal_Accion").Caption = "Valor Nominal Accion"
            .Columns("Valor_Nominal_Accion").TextAlignment = jgexAlignRight
               
           .Columns("Num_Acciones_Suscritas").Width = 1900
           .Columns("Num_Acciones_Suscritas").Caption = "Num. Acciones Suscritas"
           .Columns("Num_Acciones_Suscritas").TextAlignment = jgexAlignRight
                                 
           .Columns("Num_Acciones_Pagadas").Width = 1900
           .Columns("Num_Acciones_Pagadas").Caption = "Num. Acciones Pagadas"
           .Columns("Num_Acciones_Pagadas").TextAlignment = jgexAlignRight
                                                                              
           .Columns("Est_Operacion").Width = 500
           .Columns("Est_Operacion").Caption = "EO"
           .Columns("DescriEO").Width = 3100
           .Columns("DescriEO").Caption = "Estado Operación"
    End With
End Sub

Private Sub TxtValorNominalAccion_LostFocus()
    TxtValorNominalAccion.Text = Format(TxtValorNominalAccion, "###,###.#0")
End Sub

Public Sub Mostrar_Datos_Grilla()
    
    With DatosDetalle
            
           Call BuscaMes_Combo(CboMes, .Value(.Columns("Mes").Index))
           TxtImporteCapSocial.Text = Format(.Value(.Columns("Imp_Capital_Periodo").Index), "###,###.#0")
           TxtValorNominalAccion.Text = Format(.Value(.Columns("Valor_Nominal_Accion").Index), "###,###.#0")
           TxtNumAccionesSuscritas.Text = Format(.Value(.Columns("Num_Acciones_Suscritas").Index), "###,###.#0")
           TxtNumAccionesPagadas.Text = Format(.Value(.Columns("Num_Acciones_Pagadas").Index), "###,###.#0")
                   
           Call Buscar_Dato_Combo(1, CboEOp, .Value(.Columns("Est_Operacion").Index))
    End With
            
End Sub
