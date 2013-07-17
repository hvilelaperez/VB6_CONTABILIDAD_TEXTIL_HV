VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form Frm031100SaldoCuentas41 
   Caption         =   "LIBRO DE INVENTARIOS Y BALANCES - DETALLE DEL SALDO DE LA CUENTA 41 REMUNERACIONES Y PARTICIPACIONES POR PAGAR (2)"
   ClientHeight    =   8340
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   13785
   LinkTopic       =   "Form1"
   ScaleHeight     =   8340
   ScaleWidth      =   13785
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   3105
      Left            =   30
      TabIndex        =   5
      Top             =   0
      Width           =   13665
      Begin VB.TextBox TxtNumDocIdetidadTrab 
         Height          =   315
         Left            =   3960
         MaxLength       =   15
         TabIndex        =   29
         Top             =   2685
         Width           =   2520
      End
      Begin VB.ComboBox CboTipoDocIdentidadTrab 
         Height          =   315
         Left            =   3960
         Style           =   2  'Dropdown List
         TabIndex        =   26
         Top             =   2280
         Width           =   4710
      End
      Begin VB.TextBox TxtDesagregadoSubcta 
         Height          =   345
         Left            =   3945
         MaxLength       =   24
         TabIndex        =   24
         Top             =   1845
         Width           =   1875
      End
      Begin VB.TextBox TxtCUO 
         Height          =   345
         Left            =   3960
         MaxLength       =   40
         TabIndex        =   8
         Top             =   945
         Width           =   2670
      End
      Begin VB.ComboBox CboMes 
         Height          =   315
         Left            =   5100
         Style           =   2  'Dropdown List
         TabIndex        =   7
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
         Left            =   3960
         MaxLength       =   10
         TabIndex        =   6
         Top             =   1425
         Width           =   1875
      End
      Begin VB.Label LblCtaContable 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   5850
         TabIndex        =   31
         Top             =   1890
         Width           =   4935
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Número de Documento de Identidad del Trabajador :"
         Height          =   195
         Left            =   150
         TabIndex        =   30
         Top             =   2715
         Width           =   3735
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 2"
         Height          =   195
         Left            =   8685
         TabIndex        =   28
         Top             =   2355
         Width           =   540
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Documento de Identidad del Trabajador :"
         Height          =   195
         Left            =   390
         TabIndex        =   27
         Top             =   2310
         Width           =   3495
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Desagregado en Subcuentas :"
         Height          =   195
         Left            =   1710
         TabIndex        =   25
         Top             =   1920
         Width           =   2175
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mes :"
         Height          =   195
         Left            =   4665
         TabIndex        =   12
         Top             =   375
         Width           =   390
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cod. Unico de Operación :"
         Height          =   195
         Left            =   1995
         TabIndex        =   11
         Top             =   1020
         Width           =   1890
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Año :"
         Height          =   195
         Left            =   2835
         TabIndex        =   10
         Top             =   375
         Width           =   375
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Número Correlativo del Asiento :"
         Height          =   195
         Left            =   1620
         TabIndex        =   9
         Top             =   1500
         Width           =   2265
      End
   End
   Begin VB.Frame Frame2 
      Height          =   1875
      Left            =   15
      TabIndex        =   13
      Top             =   3000
      Width           =   13665
      Begin VB.TextBox TxtSaldoFinal 
         Alignment       =   1  'Right Justify
         Height          =   300
         Left            =   3945
         TabIndex        =   17
         Top             =   1005
         Width           =   2400
      End
      Begin VB.ComboBox CboEOp 
         Height          =   315
         Left            =   3945
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   1350
         Width           =   8130
      End
      Begin VB.TextBox TxtApellidoNomTrab 
         Height          =   300
         Left            =   3945
         MaxLength       =   100
         TabIndex        =   15
         Top             =   660
         Width           =   7170
      End
      Begin VB.TextBox TxtCodigoTrab 
         Height          =   315
         Left            =   3945
         MaxLength       =   11
         TabIndex        =   14
         Top             =   300
         Width           =   1995
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Saldo Final :"
         Height          =   195
         Left            =   3030
         TabIndex        =   21
         Top             =   1020
         Width           =   870
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Apellidos y nombres del Trabajador :"
         Height          =   195
         Left            =   1335
         TabIndex        =   20
         Top             =   675
         Width           =   2550
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Estado Operacion :"
         Height          =   195
         Left            =   2520
         TabIndex        =   19
         Top             =   1410
         Width           =   1365
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "Código del Trabajador :"
         Height          =   195
         Left            =   2250
         TabIndex        =   18
         Top             =   360
         Width           =   1650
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
      Left            =   4410
      TabIndex        =   4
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
      Left            =   7125
      TabIndex        =   3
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
      Left            =   2745
      TabIndex        =   2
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
      Left            =   1170
      TabIndex        =   1
      Top             =   7620
      Width           =   1485
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00404040&
      Height          =   3915
      Left            =   0
      TabIndex        =   22
      Top             =   3645
      Width           =   13665
      Begin GridEX20.GridEX DatosDetalle 
         Height          =   2985
         Left            =   75
         TabIndex        =   23
         Top             =   840
         Width           =   13485
         _ExtentX        =   23786
         _ExtentY        =   5265
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm031100SaldoCuentas41.frx":0000
         Column(2)       =   "Frm031100SaldoCuentas41.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm031100SaldoCuentas41.frx":016C
         FormatStyle(2)  =   "Frm031100SaldoCuentas41.frx":02A4
         FormatStyle(3)  =   "Frm031100SaldoCuentas41.frx":0354
         FormatStyle(4)  =   "Frm031100SaldoCuentas41.frx":0408
         FormatStyle(5)  =   "Frm031100SaldoCuentas41.frx":04E0
         FormatStyle(6)  =   "Frm031100SaldoCuentas41.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm031100SaldoCuentas41.frx":0678
      End
   End
End
Attribute VB_Name = "Frm031100SaldoCuentas41"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim eRs As ADODB.Recordset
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

Private Sub CboTipoDocIdentidadTrab_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Selecciona_Control(TxtNumDocIdetidadTrab)
End If
End Sub

Private Sub CmdEliminar_Click()
   '°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°° VALIDAR °°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°
   If ValidandoTextBox(Frm031100SaldoCuentas41) = True Then
            If MsgBox("Esta Seguro de Eliminar el Registro ?", vbQuestion + vbYesNo, "Eliminar") = vbYes Then
                Call EliminarRegistro
            End If
   End If
End Sub

Private Sub CmdGrabar_Click()
    '°°°°°°°°°°°°°°°° VALIDAR °°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°
    If ValidandoTextBox(Frm031100SaldoCuentas41) = True Then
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
Call Exportar_Excel("procCN_PLE_031100_Consultar", Ano, MES, Me.Caption)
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
    TxtCodigoTrab.SetFocus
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

Call Carga_TblaCon2Campos(CboTipoDocIdentidadTrab, "CN_Ple_TipDocIden", "TipDocIden", "Descripcion")

Call CargarDatos("procCN_PLE_031100_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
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
                                 
           .Columns("Num_Correla").Width = 850
           .Columns("Num_Correla").Caption = "Num_Correla"
            
           .Columns("Desagre_Sub").Width = 850
           .Columns("Desagre_Sub").Caption = "Desagre_Sub"
                                
           .Columns("Tip_Doc_Iden_Trabajador").Width = 1500
           .Columns("Tip_Doc_Iden_Trabajador").Caption = "Tip_Doc_Iden_Trabajador"
           .Columns("DescriTipoDocIdentidad").Width = 900
           .Columns("DescriTipoDocIdentidad").Caption = "DescriTipoDocIdentidad"
                           
           .Columns("Num_Doc_Iden_Tabajador").Width = 1500
           .Columns("Num_Doc_Iden_Tabajador").Caption = "Num_Doc_Iden_Tabajador"
           .Columns("Num_Doc_Iden_Tabajador").TextAlignment = jgexAlignRight
                                                        
           .Columns("Cod_Trabajador").Width = 1500
           .Columns("Cod_Trabajador").Caption = "Cod_Trabajador"
           
           .Columns("Apel_Nombre_Trabajador").Width = 1500
           .Columns("Apel_Nombre_Trabajador").Caption = "Apel_Nombre_Trabajador"
           
           .Columns("Saldo_Final").Width = 1500
           .Columns("Saldo_Final").Caption = "Saldo_Final"
           .Columns("Saldo_Final").TextAlignment = jgexAlignRight
                                                
           .Columns("Est_Operacion").Width = 500
           .Columns("Est_Operacion").Caption = "EO"
           .Columns("DescriEO").Width = 3100
           .Columns("DescriEO").Caption = "Estado Operación"
    End With
End Sub

Private Sub TxtApellidoNomTrab_KeyPress(KeyAscii As Integer)
KeyAscii = Letras(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtApellidoNomTrab.Text) = "" Then
            MsgBox "Ingrese Información el Trabajador ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtApellidoNomTrab)
        Else
            Call Selecciona_Control(TxtSaldoFinal)
        End If
    End If

End Sub

Private Sub TxtCodigoTrab_KeyPress(KeyAscii As Integer)
KeyAscii = Mayuscula_Numeros(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtCodigoTrab.Text) = "" Then
            MsgBox "Ingrese Información del Código del Trabajador ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtCodigoTrab)
        Else
            Call Selecciona_Control(TxtApellidoNomTrab)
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

Private Sub TxtDesagregadoSubcta_KeyPress(KeyAscii As Integer)
    KeyAscii = Numeros(KeyAscii)

    If KeyAscii = 13 Then
        If Trim(TxtDesagregadoSubcta.Text) = "" Then
            MsgBox "Ingrese Información de Desagregado en Subcuenta ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtDesagregadoSubcta)
        Else
            LblCtaContable.Caption = Devuelve_DescriCtaContable(CboAno, TxtDesagregadoSubcta.Text)
            If Trim(LblCtaContable.Caption) = "" Then
                MsgBox "Cuenta Contable No Existe, Verifique ..."
                Call Selecciona_Control(TxtDesagregadoSubcta)
                Exit Sub
            End If
            CboTipoDocIdentidadTrab.SetFocus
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
            Call Selecciona_Control(TxtDesagregadoSubcta)
        End If
    End If
End Sub

Private Sub TxtNumDocIdetidadTrab_KeyPress(KeyAscii As Integer)
KeyAscii = Mayuscula_Numeros(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtNumDocIdetidadTrab.Text) = "" Then
            MsgBox "Ingrese Información de Número de Identidad del Trabajador", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtNumDocIdetidadTrab)
        Else
            'EXEC RH_LISTA_TG_OPERARIO '1','25854860','',''
            If Left(CboTipoDocIdentidadTrab, 1) = "1" Then
                Dim sSQL As String
                    sSQL = "EXEC RH_LISTA_TG_OPERARIO '1','" & Trim(TxtNumDocIdetidadTrab.Text) & "','',''"
                    Set eRs = New ADODB.Recordset
                    Set eRs = CargarRecordSetDesconectado(sSQL, cCONNECT)
    
                    If Not eRs.EOF Then
                        TxtCodigoTrab.Text = eRs![COD.TRAB.]
                        TxtApellidoNomTrab.Text = eRs!TRABAJADOR
                    Else
                        TxtCodigoTrab.Text = ""
                        TxtApellidoNomTrab.Text = ""
                    End If
            Else
                        TxtCodigoTrab.Text = ""
                        TxtApellidoNomTrab.Text = ""
            End If
                
            Call Selecciona_Control(TxtCodigoTrab)
        End If
    End If
End Sub

Private Sub TxtSaldoFinal_KeyPress(KeyAscii As Integer)
KeyAscii = Numeros_Con_Decimales(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtSaldoFinal.Text) = "" Then
            MsgBox "Ingrese Información de Saldo Final ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtSaldoFinal)
        Else
            CboEOp.SetFocus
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
        
    CodTipoDocIdentidad = Trim(Left(CboTipoDocIdentidadTrab, InStr(CboTipoDocIdentidadTrab, " ") - 1))
    EstadoOP = Trim(Left(CboEOp.Text, InStr(CboEOp.Text, " ") - 1))
                                                                                                                                  
    strSQL = "EXEC procCN_PLE_031100_Grabar '" & CboAno & "','" & MES & "', '" & Trim(TxtCUO.Text) & "','" & Trim(TxtNumCorre.Text) & "','" & Trim(TxtDesagregadoSubcta.Text) & "','" & CodTipoDocIdentidad & "','" & Trim(TxtNumDocIdetidadTrab.Text) & "','" & Trim(TxtCodigoTrab.Text) & "','" & Trim(TxtApellidoNomTrab.Text) & "','" & CDbl(TxtSaldoFinal.Text) & "','" & EstadoOP & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    GuardarDatos = True
                                                                                                                                                                                              
     Call CargarDatos("procCN_PLE_031100_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
     Call Entorno
     Call Limpiar(Frm031100SaldoCuentas41)
     LblCtaContable.Caption = ""

    If CboAno.Enabled = True Then CboAno.SetFocus
    Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    GuardarDatos = False
End Function

Private Function EliminarRegistro() As Boolean
    On Error GoTo SALTO_ERROR
    Dim CodTipoDocIdentidad As String
    CodTipoDocIdentidad = Left(CboTipoDocIdentidadTrab, InStr(CboTipoDocIdentidadTrab, " ") - 1)
    
    strSQL = "EXEC procCN_PLE_031100_ELIMINAR '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "','" & Trim(TxtCUO.Text) & "','" & Trim(TxtNumCorre.Text) & "','" & Trim(TxtDesagregadoSubcta.Text) & "','" & Trim(CodTipoDocIdentidad) & "','" & Trim(TxtNumDocIdetidadTrab.Text) & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    EliminarRegistro = True

    Call CargarDatos("procCN_PLE_031100_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
    Call Entorno
    Call Limpiar(Frm031100SaldoCuentas41)
    LblCtaContable.Caption = ""
      Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    EliminarRegistro = False
End Function

Public Sub Mostrar_Datos_Grilla()
Dim TipDoc As String
    With DatosDetalle
            
           Call BuscaMes_Combo(CboMes, .Value(.Columns("Mes").Index))
           TipDoc = .Value(.Columns("Tip_Doc_Iden_Trabajador").Index)
           Call Buscar_Dato_Combo(1, CboTipoDocIdentidadTrab, TipDoc)
           
           TxtCUO.Text = .Value(.Columns("Cod_Unico_Ope").Index)
                      
           TxtNumCorre.Text = .Value(.Columns("Num_Correla").Index)
           TxtDesagregadoSubcta.Text = .Value(.Columns("Desagre_Sub").Index)
           LblCtaContable.Caption = Devuelve_DescriCtaContable(CboAno, Trim(TxtDesagregadoSubcta.Text))
           
           TxtNumDocIdetidadTrab.Text = .Value(.Columns("Num_Doc_Iden_Tabajador").Index)
           TxtCodigoTrab.Text = .Value(.Columns("Cod_Trabajador").Index)
           TxtApellidoNomTrab.Text = .Value(.Columns("Apel_Nombre_Trabajador").Index)
           TxtSaldoFinal.Text = Format(.Value(.Columns("Saldo_Final").Index), "###,###.#0")
           Call Buscar_Dato_Combo(1, CboEOp, .Value(.Columns("Est_Operacion").Index))
           
    End With
            
End Sub

