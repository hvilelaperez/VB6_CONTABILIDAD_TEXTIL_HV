VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form Frm030800SaldoCuentas30 
   Caption         =   "LIBRO DE INVENTARIOS Y BALANCES - DETALLE DEL SALDO DE LA CUENTA 30 INVERSIONES MOBILIARIAS  (2)"
   ClientHeight    =   8340
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   13785
   LinkTopic       =   "Form1"
   ScaleHeight     =   8340
   ScaleWidth      =   13785
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   2580
      Left            =   45
      TabIndex        =   1
      Top             =   -30
      Width           =   13665
      Begin VB.TextBox TxtNumCorre 
         Height          =   345
         Left            =   3960
         MaxLength       =   10
         TabIndex        =   6
         Top             =   1320
         Width           =   1875
      End
      Begin VB.ComboBox CboAno 
         Height          =   315
         Left            =   3300
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   315
         Width           =   1140
      End
      Begin VB.ComboBox CboMes 
         Height          =   315
         Left            =   5100
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   315
         Width           =   1620
      End
      Begin VB.TextBox TxtCUO 
         Height          =   345
         Left            =   3960
         MaxLength       =   40
         TabIndex        =   4
         Top             =   945
         Width           =   2670
      End
      Begin VB.ComboBox CboTipoDocIdentidadEmisor 
         Height          =   315
         Left            =   3960
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   1710
         Width           =   4710
      End
      Begin VB.TextBox TxtNumDocIdentidadEmisor 
         Height          =   315
         Left            =   3960
         MaxLength       =   15
         TabIndex        =   2
         Top             =   2070
         Width           =   2520
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Número Correlativo del Asiento :"
         Height          =   195
         Left            =   1620
         TabIndex        =   13
         Top             =   1365
         Width           =   2265
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Año :"
         Height          =   195
         Left            =   2835
         TabIndex        =   12
         Top             =   375
         Width           =   375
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
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mes :"
         Height          =   195
         Left            =   4665
         TabIndex        =   10
         Top             =   375
         Width           =   390
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Documento de Identidad del Emisor :"
         Height          =   195
         Left            =   705
         TabIndex        =   9
         Top             =   1740
         Width           =   3195
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 2"
         Height          =   195
         Left            =   8685
         TabIndex        =   8
         Top             =   1785
         Width           =   540
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Número de Documento de Identidad del Emisor :"
         Height          =   195
         Left            =   465
         TabIndex        =   7
         Top             =   2115
         Width           =   3435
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
      Left            =   1170
      TabIndex        =   24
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
      TabIndex        =   23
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
      TabIndex        =   22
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
      Left            =   4410
      TabIndex        =   21
      Top             =   7620
      Width           =   1485
   End
   Begin VB.Frame Frame2 
      Height          =   2715
      Left            =   45
      TabIndex        =   14
      Top             =   2445
      Width           =   13665
      Begin VB.TextBox TxtProvisionTotalTitulos 
         Alignment       =   1  'Right Justify
         Height          =   300
         Left            =   3930
         TabIndex        =   34
         Top             =   1980
         Width           =   2400
      End
      Begin VB.TextBox TxtCostoTotalTitulos 
         Alignment       =   1  'Right Justify
         Height          =   300
         Left            =   3930
         TabIndex        =   31
         Top             =   1665
         Width           =   2400
      End
      Begin VB.TextBox TxtCantidadTitulo 
         Alignment       =   1  'Right Justify
         Height          =   300
         Left            =   3930
         TabIndex        =   29
         Top             =   1350
         Width           =   2400
      End
      Begin VB.ComboBox CboCodigoTitulo 
         Height          =   315
         Left            =   3930
         Style           =   2  'Dropdown List
         TabIndex        =   28
         Top             =   600
         Width           =   6495
      End
      Begin VB.TextBox TxtApellidoNomEmisor 
         Height          =   300
         Left            =   3930
         MaxLength       =   100
         TabIndex        =   17
         Top             =   240
         Width           =   7170
      End
      Begin VB.ComboBox CboEOp 
         Height          =   315
         Left            =   3930
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   2295
         Width           =   8130
      End
      Begin VB.TextBox TxtValorNominalUniTitulo 
         Alignment       =   1  'Right Justify
         Height          =   300
         Left            =   3930
         TabIndex        =   15
         Top             =   1005
         Width           =   2400
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "Valor en Libros -  Provisión Total de los Titulos :"
         Height          =   195
         Left            =   540
         TabIndex        =   35
         Top             =   2025
         Width           =   3345
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 15"
         Height          =   195
         Left            =   10425
         TabIndex        =   33
         Top             =   660
         Width           =   630
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Valor en Libros -  Costo Total de los Titulos :"
         Height          =   195
         Left            =   780
         TabIndex        =   32
         Top             =   1710
         Width           =   3105
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Cantidad de Titulos :"
         Height          =   195
         Left            =   2430
         TabIndex        =   30
         Top             =   1380
         Width           =   1455
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Codigo del Titulo :"
         Height          =   195
         Left            =   2610
         TabIndex        =   27
         Top             =   645
         Width           =   1275
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Estado Operacion :"
         Height          =   195
         Left            =   2520
         TabIndex        =   20
         Top             =   2355
         Width           =   1365
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Apellidos y Nombres o Razón Social del Emisor:"
         Height          =   195
         Left            =   525
         TabIndex        =   19
         Top             =   270
         Width           =   3360
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Valor Nominal Unitario del Titulo :"
         Height          =   195
         Left            =   1545
         TabIndex        =   18
         Top             =   1050
         Width           =   2340
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00404040&
      Height          =   3915
      Left            =   0
      TabIndex        =   25
      Top             =   3645
      Width           =   13710
      Begin GridEX20.GridEX DatosDetalle 
         Height          =   2730
         Left            =   60
         TabIndex        =   26
         Top             =   1110
         Width           =   13560
         _ExtentX        =   23918
         _ExtentY        =   4815
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm030800SaldoCuentas30.frx":0000
         Column(2)       =   "Frm030800SaldoCuentas30.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm030800SaldoCuentas30.frx":016C
         FormatStyle(2)  =   "Frm030800SaldoCuentas30.frx":02A4
         FormatStyle(3)  =   "Frm030800SaldoCuentas30.frx":0354
         FormatStyle(4)  =   "Frm030800SaldoCuentas30.frx":0408
         FormatStyle(5)  =   "Frm030800SaldoCuentas30.frx":04E0
         FormatStyle(6)  =   "Frm030800SaldoCuentas30.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm030800SaldoCuentas30.frx":0678
      End
   End
End
Attribute VB_Name = "Frm030800SaldoCuentas30"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CboAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    CboMes.SetFocus
End If
End Sub

Private Sub CboCodigoTitulo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Selecciona_Control(TxtValorNominalUniTitulo)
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

Private Sub CboTipoDocIdentidadEmisor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       Call Selecciona_Control(TxtNumDocIdentidadEmisor)
    End If
End Sub

Private Sub CmdEliminar_Click()
   '°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°° VALIDAR °°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°
   If ValidandoTextBox(Frm030800SaldoCuentas30) = True Then
            If MsgBox("Esta Seguro de Eliminar el Registro ?", vbQuestion + vbYesNo, "Eliminar") = vbYes Then
                Call EliminarRegistro
            End If
   End If
End Sub

Private Sub CmdGrabar_Click()
    '°°°°°°°°°°°°°°°° VALIDAR °°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°
    If ValidandoTextBox(Frm030800SaldoCuentas30) = True Then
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
    
Call Exportar_Excel("procCN_PLE_030800_Consultar", Ano, MES, Me.Caption)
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
    TxtApellidoNomEmisor.SetFocus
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

Call Carga_TblaCon2Campos(CboTipoDocIdentidadEmisor, "CN_Ple_TipDocIden", "TipDocIden", "Descripcion")

Call Carga_TblaCon2Campos(CboCodigoTitulo, "CN_Ple_TipoTitulo", "CodTipTitu", "Descripcion")
 
Call CargarDatos("procCN_PLE_030800_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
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
                              
           .Columns("Tip_Doc_Iden_Emisor").Width = 1000
           .Columns("Tip_Doc_Iden_Emisor").Caption = "Tipo. Doc. Iden. Emisor"
           .Columns("DescriTipoDocIdentidad").Width = 1800
           .Columns("DescriTipoDocIdentidad").Caption = "Descripción Doc."
                                                      
           .Columns("Num_Doc_Iden_Emisor").Width = 1000
           .Columns("Num_Doc_Iden_Emisor").Caption = "Num. Doc. Iden. Emisor"
           
           .Columns("Apel_Nombre_o_Razon_Social").Width = 1500
           .Columns("Apel_Nombre_o_Razon_Social").Caption = "Apellidos o Razón Social"
                           
           .Columns("Cod_Titulo").Width = 900
           .Columns("Cod_Titulo").Caption = "Cod_Titulo"
           .Columns("Descri_CodTitulo").Width = 1200
           .Columns("Descri_CodTitulo").Caption = "Descri_CodTitulo"
           
        
           .Columns("Val_Nominal_Uni_Titulo").Width = 1500
           .Columns("Val_Nominal_Uni_Titulo").Caption = "Val_Nominal_Uni_Titulo"
           .Columns("Val_Nominal_Uni_Titulo").TextAlignment = jgexAlignRight
           
           .Columns("Cant_Titulos").Width = 1500
           .Columns("Cant_Titulos").Caption = "Cant_Titulos"
           .Columns("Cant_Titulos").TextAlignment = jgexAlignRight
           
           .Columns("Costo_Total_Titulos").Width = 1500
           .Columns("Costo_Total_Titulos").Caption = "Costo_Total_Titulos"
           .Columns("Costo_Total_Titulos").TextAlignment = jgexAlignRight
                                                                                           
           .Columns("Provi_Total_Titulos").Width = 1500
           .Columns("Provi_Total_Titulos").Caption = "Provi_Total_Titulos"
           .Columns("Provi_Total_Titulos").TextAlignment = jgexAlignRight
                                                                                       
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
    Dim CodTitulo As String
    
    Ano = CboAno
    MES = Format(CboMes.ListIndex + 1, "00")
        
    TipDoc = Trim(Left(CboTipoDocIdentidadEmisor, InStr(CboTipoDocIdentidadEmisor, " ") - 1))
    CodTitulo = Trim(Left(CboCodigoTitulo, InStr(CboCodigoTitulo, " ") - 1))
    EstadoOP = Trim(Left(CboEOp.Text, InStr(CboEOp.Text, " ") - 1))
                                                                                                                                                     
    strSQL = "EXEC procCN_PLE_030800_Grabar '" & CboAno & "','" & MES & "', '" & Trim(TxtCUO.Text) & "','" & Trim(TxtNumCorre.Text) & "','" & TipDoc & "','" & Trim(TxtNumDocIdentidadEmisor.Text) & "','" & Trim(TxtApellidoNomEmisor.Text) & "','" & Trim(CodTitulo) & "','" & CDbl(TxtValorNominalUniTitulo.Text) & "','" & CDbl(TxtCantidadTitulo.Text) & "','" & CDbl(TxtCostoTotalTitulos.Text) & "','" & CDbl(TxtProvisionTotalTitulos.Text) & "','" & EstadoOP & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    GuardarDatos = True
                                                                                                                                                                                              
     Call CargarDatos("procCN_PLE_030800_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
     Call Entorno
     Call Limpiar(Frm030800SaldoCuentas30)
     

    If CboAno.Enabled = True Then CboAno.SetFocus
    Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    GuardarDatos = False
End Function
Private Function EliminarRegistro() As Boolean
    On Error GoTo SALTO_ERROR
    Dim CodTipoDocIdentidad As String
    CodTipoDocIdentidad = Left(CboTipoDocIdentidadEmisor, InStr(CboTipoDocIdentidadEmisor, " ") - 1)
        
    strSQL = "EXEC procCN_PLE_030800_ELIMINAR '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "','" & Trim(TxtCUO.Text) & "','" & Trim(TxtNumCorre.Text) & "','" & Trim(CodTipoDocIdentidad) & "','" & Trim(TxtNumDocIdentidadEmisor.Text) & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    EliminarRegistro = True

    Call CargarDatos("procCN_PLE_030800_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
    Call Entorno
    Call Limpiar(Frm030800SaldoCuentas30)
    
      Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    EliminarRegistro = False
End Function

Private Sub TxtApellidoNomEmisor_KeyPress(KeyAscii As Integer)
    KeyAscii = valida_letras(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtApellidoNomEmisor.Text) = "" Then
            MsgBox "Ingrese Información de Nombre del Emisor", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtApellidoNomEmisor)
        Else
            CboCodigoTitulo.SetFocus
        End If
    End If
End Sub

Private Sub TxtCantidadTitulo_KeyPress(KeyAscii As Integer)
  KeyAscii = Numeros_Con_Decimales(KeyAscii)

    If KeyAscii = 13 Then
        If Trim(TxtCantidadTitulo.Text) = "" Then
            MsgBox "Ingrese Información del Valor Nominal ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtCantidadTitulo)
        Else
            Call Selecciona_Control(TxtCostoTotalTitulos)
        End If
    End If
End Sub



Private Sub TxtCostoTotalTitulos_KeyPress(KeyAscii As Integer)
  KeyAscii = Numeros_Con_Decimales(KeyAscii)

    If KeyAscii = 13 Then
        If Trim(TxtCostoTotalTitulos.Text) = "" Then
            MsgBox "Ingrese Información del Costo Total de Titulos", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtCostoTotalTitulos)
        Else
            TxtProvisionTotalTitulos.Text = CDbl(TxtCantidadTitulo.Text) * CDbl(TxtCostoTotalTitulos.Text)
            Call Selecciona_Control(TxtProvisionTotalTitulos)
        End If
    End If
End Sub

Private Sub TxtCostoTotalTitulos_LostFocus()
    TxtCostoTotalTitulos.Text = Format(TxtCostoTotalTitulos.Text, "###,###.#0")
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

Private Sub TxtNumCorre_KeyPress(KeyAscii As Integer)
    KeyAscii = valida_letras(KeyAscii)

    If KeyAscii = 13 Then
        If Trim(TxtNumCorre.Text) = "" Then
            MsgBox "Ingrese Información de Número Correlativo del Asiento", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtNumCorre)
        Else
            CboTipoDocIdentidadEmisor.SetFocus
        End If
    End If
End Sub

Private Sub TxtNumDocIdentidadEmisor_KeyPress(KeyAscii As Integer)
    KeyAscii = valida_letras(KeyAscii)

    If KeyAscii = 13 Then
        If Trim(TxtNumDocIdentidadEmisor.Text) = "" Then
            MsgBox "Ingrese Información del Número de Doc. Identidad del Emisor", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtNumDocIdentidadEmisor)
        Else
            Call Selecciona_Control(TxtApellidoNomEmisor)
        End If
    End If
End Sub

Private Sub TxtProvisionTotalTitulos_KeyPress(KeyAscii As Integer)
  KeyAscii = Numeros_Con_Decimales(KeyAscii)

    If KeyAscii = 13 Then
        If Trim(TxtProvisionTotalTitulos.Text) = "" Then
            MsgBox "Ingrese Información de la Provisión Total", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtProvisionTotalTitulos)
        Else
            CboEOp.SetFocus
        End If
    End If
End Sub

Private Sub TxtProvisionTotalTitulos_LostFocus()
TxtProvisionTotalTitulos.Text = Format(TxtProvisionTotalTitulos.Text, "###,###.#0")
End Sub

Private Sub TxtValorNominalUniTitulo_KeyPress(KeyAscii As Integer)
    KeyAscii = Numeros_Con_Decimales(KeyAscii)

    If KeyAscii = 13 Then
        If Trim(TxtValorNominalUniTitulo.Text) = "" Then
            MsgBox "Ingrese Información del Valor Nominal ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtValorNominalUniTitulo)
        Else
            Call Selecciona_Control(TxtCantidadTitulo)
        End If
    End If
End Sub

Private Sub TxtValorNominalUniTitulo_LostFocus()
    TxtValorNominalUniTitulo.Text = Format(TxtValorNominalUniTitulo.Text, "###,###.#0")
End Sub
Public Sub Mostrar_Datos_Grilla()
Dim TipDoc As String
    With DatosDetalle
            
           Call BuscaMes_Combo(CboMes, .Value(.Columns("Mes").Index))
           TipDoc = .Value(.Columns("Tip_Doc_Iden_Emisor").Index)
           Call Buscar_Dato_Combo(1, CboTipoDocIdentidadEmisor, TipDoc)
           
           TxtCUO.Text = .Value(.Columns("Cod_Unico_Ope").Index)
           TxtNumCorre.Text = .Value(.Columns("Num_Correla").Index)
           TxtNumDocIdentidadEmisor.Text = .Value(.Columns("Num_Doc_Iden_Emisor").Index)
           TxtApellidoNomEmisor.Text = .Value(.Columns("Apel_Nombre_o_Razon_Social").Index)
           
           Call Buscar_Dato_Combo(2, CboCodigoTitulo, .Value(.Columns("Cod_Titulo").Index))
           TxtValorNominalUniTitulo.Text = .Value(.Columns("Descri_CodTitulo").Index)
           TxtCantidadTitulo.Text = .Value(.Columns("Cant_Titulos").Index)
           TxtCostoTotalTitulos.Text = Format(.Value(.Columns("Costo_Total_Titulos").Index), "###,###.#0")
           TxtProvisionTotalTitulos.Text = .Value(.Columns("Provi_Total_Titulos").Index)
           Call Buscar_Dato_Combo(1, CboEOp, .Value(.Columns("Est_Operacion").Index))
           
    End With
            
End Sub
