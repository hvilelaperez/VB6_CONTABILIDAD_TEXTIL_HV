VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form Frm030700SaldoCuenta20 
   Caption         =   $"FrmSaldoCuenta20.frx":0000
   ClientHeight    =   8325
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   14355
   LinkTopic       =   "Form1"
   ScaleHeight     =   8325
   ScaleWidth      =   14355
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
      Left            =   4665
      TabIndex        =   37
      Top             =   7635
      Width           =   1485
   End
   Begin VB.Frame Frame1 
      Height          =   2220
      Left            =   75
      TabIndex        =   1
      Top             =   0
      Width           =   14205
      Begin VB.TextBox TxtCodPropioExistencia 
         Height          =   330
         Left            =   3255
         MaxLength       =   24
         TabIndex        =   34
         Top             =   1770
         Width           =   2295
      End
      Begin VB.ComboBox CboTipoExistencia 
         Height          =   315
         Left            =   3255
         Style           =   2  'Dropdown List
         TabIndex        =   23
         Top             =   1320
         Width           =   4725
      End
      Begin VB.ComboBox CboCodCatalogoUtilizado 
         Height          =   315
         Left            =   3255
         Style           =   2  'Dropdown List
         TabIndex        =   21
         Top             =   900
         Width           =   4725
      End
      Begin VB.ComboBox CboAno 
         Height          =   315
         Left            =   3285
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   270
         Width           =   1140
      End
      Begin VB.ComboBox CboMes 
         Height          =   315
         Left            =   5085
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   270
         Width           =   1620
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 5"
         Height          =   195
         Left            =   7965
         TabIndex        =   24
         Top             =   1410
         Width           =   540
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 13"
         Height          =   195
         Left            =   7965
         TabIndex        =   22
         Top             =   960
         Width           =   630
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cod. Propio de la Existencia :"
         Height          =   195
         Left            =   1095
         TabIndex        =   7
         Top             =   1845
         Width           =   2070
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Existencia :"
         Height          =   195
         Left            =   1770
         TabIndex        =   6
         Top             =   1395
         Width           =   1395
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Año :"
         Height          =   195
         Left            =   2820
         TabIndex        =   5
         Top             =   330
         Width           =   375
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cod. Catálogo Utilizado :"
         Height          =   195
         Left            =   1425
         TabIndex        =   4
         Top             =   960
         Width           =   1740
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mes :"
         Height          =   195
         Left            =   4650
         TabIndex        =   3
         Top             =   330
         Width           =   390
      End
   End
   Begin VB.Frame Frame2 
      Height          =   2535
      Left            =   75
      TabIndex        =   11
      Top             =   2115
      Width           =   14205
      Begin VB.ComboBox CboEOp 
         Height          =   315
         Left            =   3225
         Style           =   2  'Dropdown List
         TabIndex        =   36
         Top             =   2070
         Width           =   8130
      End
      Begin VB.TextBox TxtCostoTotal 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   9690
         MaxLength       =   24
         TabIndex        =   29
         Top             =   1695
         Width           =   1620
      End
      Begin VB.TextBox TxtCostoUniExis 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   7245
         MaxLength       =   24
         TabIndex        =   30
         Top             =   1695
         Width           =   1440
      End
      Begin VB.TextBox TxtCantiExis 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   3225
         MaxLength       =   24
         TabIndex        =   31
         Top             =   1695
         Width           =   1680
      End
      Begin VB.ComboBox CboCodUM 
         Height          =   315
         Left            =   3225
         Style           =   2  'Dropdown List
         TabIndex        =   25
         Top             =   960
         Width           =   4605
      End
      Begin VB.TextBox TxtDescriExis 
         Height          =   330
         Left            =   3225
         MaxLength       =   80
         TabIndex        =   32
         Top             =   585
         Width           =   8100
      End
      Begin VB.TextBox TxtCodEAC_ 
         Height          =   330
         Left            =   3240
         MaxLength       =   16
         TabIndex        =   33
         Top             =   165
         Width           =   2295
      End
      Begin VB.ComboBox CboMetEva 
         Height          =   315
         Left            =   3225
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   1320
         Width           =   8130
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         Caption         =   "Estado Operacion :"
         Height          =   195
         Left            =   1800
         TabIndex        =   35
         Top             =   2115
         Width           =   1365
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "CostoTotal :"
         Height          =   195
         Left            =   8820
         TabIndex        =   28
         Top             =   1785
         Width           =   855
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 14"
         Height          =   195
         Left            =   11370
         TabIndex        =   27
         Top             =   1380
         Width           =   630
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 6"
         Height          =   195
         Left            =   7875
         TabIndex        =   26
         Top             =   1020
         Width           =   540
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Costo Unitario de la Existencia :"
         Height          =   195
         Left            =   4965
         TabIndex        =   20
         Top             =   1740
         Width           =   2235
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Cantidad de la Existencia :"
         Height          =   195
         Left            =   1290
         TabIndex        =   19
         Top             =   1725
         Width           =   1875
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Cod. Metodo Evaluación :"
         Height          =   195
         Left            =   1320
         TabIndex        =   16
         Top             =   1365
         Width           =   1845
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion de Existencia :"
         Height          =   195
         Left            =   1245
         TabIndex        =   15
         Top             =   645
         Width           =   1920
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Cod. Existencia de Acuerdo al Catálogo  :"
         Height          =   195
         Left            =   225
         TabIndex        =   14
         Top             =   285
         Width           =   2940
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Cod. Unidad de Medida :"
         Height          =   195
         Left            =   1395
         TabIndex        =   13
         Top             =   1005
         Width           =   1770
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
      Left            =   1170
      TabIndex        =   10
      Top             =   7695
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
      Left            =   2700
      TabIndex        =   9
      Top             =   7680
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
      Left            =   7125
      TabIndex        =   8
      Top             =   7680
      Width           =   1485
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00404040&
      Height          =   3750
      Left            =   75
      TabIndex        =   17
      Top             =   3825
      Width           =   14205
      Begin GridEX20.GridEX DatosDetalle 
         Height          =   3195
         Left            =   120
         TabIndex        =   18
         Top             =   360
         Width           =   13920
         _ExtentX        =   24553
         _ExtentY        =   5636
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "FrmSaldoCuenta20.frx":008A
         Column(2)       =   "FrmSaldoCuenta20.frx":0152
         FormatStylesCount=   6
         FormatStyle(1)  =   "FrmSaldoCuenta20.frx":01F6
         FormatStyle(2)  =   "FrmSaldoCuenta20.frx":032E
         FormatStyle(3)  =   "FrmSaldoCuenta20.frx":03DE
         FormatStyle(4)  =   "FrmSaldoCuenta20.frx":0492
         FormatStyle(5)  =   "FrmSaldoCuenta20.frx":056A
         FormatStyle(6)  =   "FrmSaldoCuenta20.frx":0622
         ImageCount      =   0
         PrinterProperties=   "FrmSaldoCuenta20.frx":0702
      End
   End
End
Attribute VB_Name = "Frm030700SaldoCuenta20"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CboAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    CboMes.SetFocus
End If
End Sub

Private Sub CboCodCatalogoUtilizado_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    CboTipoExistencia.SetFocus
End If
End Sub

Private Sub CboCodUM_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    CboMetEva.SetFocus
End If
End Sub

Private Sub CboEOp_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    CmdGrabar.SetFocus
End If
End Sub

Private Sub CboMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    CboCodCatalogoUtilizado.SetFocus
End If
End Sub

Private Sub CboMetEva_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Selecciona_Control(TxtCantiExis)
    End If
End Sub

Private Sub CboTipoExistencia_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Selecciona_Control(TxtCodPropioExistencia)
End If
End Sub

Private Sub CmdEliminar_Click()

   If ValidandoTextBox(Frm030700SaldoCuenta20) = True Then

            If MsgBox("Esta Seguro de Eliminar el Registro ?", vbQuestion + vbYesNo, "Eliminar") = vbYes Then
                Call EliminarRegistro
            End If
    End If
End Sub

Private Sub CmdGrabar_Click()
    
    If ValidandoTextBox(Frm030700SaldoCuenta20) = True Then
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

Call Exportar_Excel("procCN_PLE_030700_Consultar", Ano, MES, Me.Caption)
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
    TxtCodEAC_.SetFocus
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
'table 13
Call Carga_TblaCon2Campos(CboCodCatalogoUtilizado, "CN_Ple_CatalogoExistencia", "CodCatExi", "Descripcion")
'table 5
Call Carga_TblaCon2Campos(CboTipoExistencia, "CN_Ple_TipoExistencia", "CodExistencia", "Descripcion")
'table 6
Call Carga_TblaCon2Campos(CboCodUM, "CN_Ple_UnidadMedida", "CodUM", "Descripcion")
'table 14
Call Carga_TblaCon2Campos(CboMetEva, "CN_Ple_MetodoValuacion", "CodMetVal", "Descripcion")

Call CargarDatos("procCN_PLE_030700_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
Call Entorno


End Sub

Public Sub Entorno()
    With DatosDetalle
            .Columns("Ano").Width = 500
            .Columns("Ano").Caption = "Ano"
            
            .Columns("Mes").Width = 500
            .Columns("Mes").Caption = "Mes"
            
           
            .Columns("Cod_Catalogo").Width = 1000
            .Columns("Cod_Catalogo").Caption = "Cod. Catalogo"
            .Columns("DecriCatalogo").Width = 1500
            .Columns("DecriCatalogo").Caption = "Catalogo"
                     
            .Columns("Tipo_Existencia").Width = 1000
            .Columns("Tipo_Existencia").Caption = "Tip. Existencia"
            .Columns("DescriExistencia").Width = 1500
            .Columns("DescriExistencia").Caption = "Descri. Existencia"
           
               
           .Columns("Cod_Propio_Existencia").Width = 1200
           .Columns("Cod_Propio_Existencia").Caption = "Cod. Propio Existencia."
                                 
           .Columns("Cod_Existencia").Width = 800
           .Columns("Cod_Existencia").Caption = "Cod. Existencia"
           
           .Columns("Descri_Existencia").Width = 1500
           .Columns("Descri_Existencia").Caption = "Descri. Existencia"
           
           
           .Columns("Cod_UMedida").Width = 1000
           .Columns("Cod_UMedida").Caption = "Cod. UM"
           .Columns("DescriUM").Width = 1000
           .Columns("DescriUM").Caption = "dESCRI. UM"
           
           .Columns("Cod_Meto_Val_Utilizado").Width = 1000
           .Columns("Cod_Meto_Val_Utilizado").Caption = "Cod. Eval"
           .Columns("DescriMetoVal").Width = 1500
           .Columns("DescriMetoVal").Caption = "Descri. Eval"
           
           .Columns("Cantidad").Width = 1300
           .Columns("Cantidad").Caption = "Cant. Existencia"
           .Columns("Cantidad").TextAlignment = jgexAlignRight
           
           .Columns("Costo_Uni_Existencia").Width = 1300
           .Columns("Costo_Uni_Existencia").Caption = "Costo Unidad"
           .Columns("Costo_Uni_Existencia").TextAlignment = jgexAlignRight

           .Columns("Costo_Total").Width = 1300
           .Columns("Costo_Total").Caption = "Costo Total"
           .Columns("Costo_Total").TextAlignment = jgexAlignRight
            
           .Columns("Est_Operacion").Width = 500
           .Columns("Est_Operacion").Caption = "EO"
           .Columns("DescriEO").Width = 1400
           .Columns("DescriEO").Caption = "Estado Operación"
    End With
End Sub

Private Sub TxtCantiExis_KeyPress(KeyAscii As Integer)
KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtCantiExis.Text) = "" Then
            MsgBox "Ingrese Información de Cantidad ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtCantiExis)
        Else
            Call Selecciona_Control(TxtCostoUniExis)
        End If
    End If
End Sub

Private Sub TxtCantiExis_LostFocus()
TxtCantiExis.Text = Format(TxtCantiExis, "###,###.#######0")
End Sub

Private Sub TxtCodEAC__KeyPress(KeyAscii As Integer)
    KeyAscii = Numeros(KeyAscii)
    If KeyAscii = 13 Then
        'If Trim(TxtCodEAC.Text) = "" Then
        '    MsgBox "Ingrese Información de Codigo Existencia Por Catalogo ", vbCritical, "Falta Ingresar"
        '    Call Selecciona_Control(TxtCodEAC)
        'Else
            Call Selecciona_Control(TxtDescriExis)
        'End If
    End If
End Sub

Private Sub TxtCodPropioExistencia_KeyPress(KeyAscii As Integer)
    KeyAscii = valida_letras(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtCodPropioExistencia.Text) = "" Then
            MsgBox "Ingrese Información de Codigo Propio de Existencia", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtCodPropioExistencia)
        Else
            Call Selecciona_Control(TxtCodEAC_)
        End If
    End If
End Sub


Private Sub TxtCostoTotal_KeyPress(KeyAscii As Integer)
    KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtCostoTotal.Text) = "" Then
            MsgBox "Ingrese Información de Costo Total", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtCostoTotal)
        Else
            CboEOp.SetFocus
        End If
    End If
End Sub

Private Sub TxtCostoUniExis_KeyPress(KeyAscii As Integer)
    KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtCostoUniExis.Text) = "" Then
            MsgBox "Ingrese Información de Costo", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtCostoUniExis)
        Else
            'Call Selecciona_Control(TxtCostoTotal)
            TxtCostoTotal.Text = Format(TxtCantiExis.Text * TxtCostoUniExis.Text, "###,###.#0")
            CmdGrabar.SetFocus
        End If
    End If

End Sub


Private Sub TxtCostoUniExis_LostFocus()
TxtCostoUniExis.Text = Format(TxtCostoUniExis.Text, "###,###.#######0")
End Sub

Private Sub TxtDescriExis_KeyPress(KeyAscii As Integer)
KeyAscii = valida_letras(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtDescriExis.Text) = "" Then
            MsgBox "Ingrese Descripción de Existencia", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtDescriExis)
        Else
           CboCodUM.SetFocus
        End If
    End If
End Sub
Private Function GuardarDatos() As Boolean
    On Error GoTo SALTO_ERROR
    Dim Cod_Catalogo As String
    Dim Tipo_Existencia As String
    Dim Cod_Propio_Existencia As String
    Dim Cod_Existencia As String
    Dim Descri_Existencia As String
    Dim Cod_UMedida As String
    Dim Cod_Meto_Val_Utilizado As Double
    Dim Cant_Existencia As Double
    Dim Costo_Uni_Existencia As Double
    Dim Costo_Total As Double
    Dim EstadoOP As String
    
    Cod_Catalogo = Left(CboCodCatalogoUtilizado, InStr(CboCodCatalogoUtilizado, " ") - 1)
    Tipo_Existencia = Left(CboTipoExistencia, InStr(CboTipoExistencia, " ") - 1)
    Cod_Propio_Existencia = TxtCodPropioExistencia.Text
    Cod_Existencia = TxtCodEAC_.Text
    Descri_Existencia = TxtDescriExis.Text
    Cod_UMedida = Left(CboCodUM, InStr(CboCodUM, " ") - 1)
    Cod_Meto_Val_Utilizado = Left(CboMetEva, InStr(CboMetEva, " ") - 1)
    Cant_Existencia = CDbl(TxtCantiExis.Text)
    Costo_Uni_Existencia = CDbl(TxtCostoUniExis.Text)
    Costo_Total = CDbl(TxtCostoTotal.Text)

    EstadoOP = Left(CboEOp.Text, InStr(CboEOp.Text, " ") - 1)
        
    strSQL = "EXEC procCN_PLE_030700_Grabar '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "', '" & Cod_Catalogo & "','" & Tipo_Existencia & "','" & Cod_Propio_Existencia & "','" & Cod_Existencia & "','" & Descri_Existencia & "','" & Cod_UMedida & "','" & Cod_Meto_Val_Utilizado & "','" & Cant_Existencia & "','" & Costo_Uni_Existencia & "','" & Costo_Total & "','" & EstadoOP & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    GuardarDatos = True
    
    Call CargarDatos("procCN_PLE_030700_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
    Call Entorno
    Call Limpiar(Frm030700SaldoCuenta20)

    If CboAno.Enabled = True Then CboAno.SetFocus
    Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    GuardarDatos = False
End Function

Public Sub Mostrar_Datos_Grilla()
    With DatosDetalle
                                                       
            Call Buscar_Dato_Combo(1, CboCodCatalogoUtilizado, .Value(.Columns("Cod_Catalogo").Index))
            Call Buscar_Dato_Combo(2, CboTipoExistencia, .Value(.Columns("Tipo_Existencia").Index))
            TxtCodPropioExistencia.Text = .Value(.Columns("Cod_Propio_Existencia").Index)
            TxtCodEAC_.Text = .Value(.Columns("Cod_Existencia").Index)
            TxtDescriExis.Text = .Value(.Columns("Descri_Existencia").Index)
           
            Call Buscar_Dato_Combo(3, CboCodUM, .Value(.Columns("Cod_UMedida").Index))
            Call Buscar_Dato_Combo(1, CboMetEva, .Value(.Columns("Cod_Meto_Val_Utilizado").Index))
            
           TxtCantiExis.Text = Format(.Value(.Columns("Cantidad").Index), "###,###.#0")
           TxtCostoUniExis.Text = Format(.Value(.Columns("Costo_Uni_Existencia").Index), "###,###.#0")
           TxtCostoTotal.Text = Format(.Value(.Columns("Costo_Total").Index), "###,###.#0")
                      
           Call Buscar_Dato_Combo(1, CboEOp, .Value(.Columns("Est_Operacion").Index))
                        
    End With
            
End Sub
Private Function EliminarRegistro() As Boolean
    On Error GoTo SALTO_ERROR
                    
    Dim Cod_Catalogo As String
    Dim Tipo_Existencia As String
    Dim Cod_Propio_Existencia As String
            
    Cod_Catalogo = Left(Trim(CboCodCatalogoUtilizado), InStr(CboCodCatalogoUtilizado, " ") - 1)
    Tipo_Existencia = Left(Trim(CboTipoExistencia), InStr(CboTipoExistencia, " ") - 1)
    Cod_Propio_Existencia = Trim(TxtCodPropioExistencia.Text)
    
        
    strSQL = "EXEC procCN_PLE_030700_ELIMINAR '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "', '" & Cod_Catalogo & "','" & Tipo_Existencia & "','" & Cod_Propio_Existencia & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    EliminarRegistro = True
    
    Call CargarDatos("procCN_PLE_030700_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
    Call Entorno
    Call Limpiar(Frm030700SaldoCuenta20)

      Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    EliminarRegistro = False
End Function

