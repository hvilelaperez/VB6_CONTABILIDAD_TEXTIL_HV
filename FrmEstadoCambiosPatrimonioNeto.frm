VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form Frm031900EstadoCambiosPatrimonioNeto 
   Caption         =   "3.19 LIBRO DE INVENTARIOS Y BALANCES - ESTADO DE CAMBIOS EN EL PATRIMONIO NETO"
   ClientHeight    =   8700
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   12585
   LinkTopic       =   "Form1"
   ScaleHeight     =   8700
   ScaleWidth      =   12585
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
      Height          =   585
      Left            =   4200
      TabIndex        =   43
      Top             =   8040
      Width           =   1485
   End
   Begin VB.Frame Frame1 
      Height          =   1920
      Left            =   90
      TabIndex        =   0
      Top             =   15
      Width           =   12405
      Begin VB.ComboBox CboCodCatalogo 
         Height          =   315
         Left            =   3390
         Style           =   2  'Dropdown List
         TabIndex        =   36
         Top             =   1035
         Width           =   8115
      End
      Begin VB.ComboBox CboCodRubroEF 
         Height          =   315
         Left            =   3390
         Style           =   2  'Dropdown List
         TabIndex        =   35
         Top             =   1485
         Width           =   8115
      End
      Begin VB.ComboBox CboMes 
         Height          =   315
         Left            =   5145
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   360
         Width           =   1620
      End
      Begin VB.ComboBox CboAno 
         Height          =   315
         Left            =   3345
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   360
         Width           =   1140
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Código del Catálogo :"
         Height          =   195
         Left            =   1740
         TabIndex        =   42
         Top             =   1095
         Width           =   1515
      End
      Begin VB.Label Label21 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Código del Rubro Estado Financiero  :"
         Height          =   195
         Left            =   570
         TabIndex        =   41
         Top             =   1545
         Width           =   2685
      End
      Begin VB.Label Label23 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 34"
         Height          =   195
         Left            =   11490
         TabIndex        =   38
         Top             =   1530
         Width           =   630
      End
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 22"
         Height          =   195
         Left            =   11490
         TabIndex        =   37
         Top             =   1110
         Width           =   630
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mes :"
         Height          =   195
         Left            =   4710
         TabIndex        =   4
         Top             =   420
         Width           =   390
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Año :"
         Height          =   195
         Left            =   2880
         TabIndex        =   3
         Top             =   420
         Width           =   375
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
      Height          =   600
      Left            =   6540
      TabIndex        =   32
      Top             =   8025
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
      TabIndex        =   31
      Top             =   8025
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
      Left            =   600
      TabIndex        =   30
      Top             =   8025
      Width           =   1485
   End
   Begin VB.Frame Frame2 
      Height          =   3180
      Left            =   90
      TabIndex        =   5
      Top             =   1830
      Width           =   12405
      Begin VB.TextBox TxtAccionesInversion 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   8415
         MaxLength       =   24
         TabIndex        =   40
         Top             =   255
         Width           =   1695
      End
      Begin VB.TextBox TxtCapitalAdicionar 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   3420
         MaxLength       =   12
         TabIndex        =   17
         Top             =   645
         Width           =   1680
      End
      Begin VB.TextBox TxtResultadosNoRealizados 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   8415
         MaxLength       =   24
         TabIndex        =   16
         Top             =   630
         Width           =   1695
      End
      Begin VB.ComboBox CboEOp 
         Height          =   315
         Left            =   3390
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   2610
         Width           =   8130
      End
      Begin VB.TextBox TxtCapital 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   3420
         MaxLength       =   100
         TabIndex        =   14
         Top             =   240
         Width           =   1680
      End
      Begin VB.TextBox TxtReservasLegales 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   3420
         MaxLength       =   12
         TabIndex        =   13
         Top             =   1020
         Width           =   1680
      End
      Begin VB.TextBox TxtOtrasReservas 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   8415
         MaxLength       =   12
         TabIndex        =   12
         Top             =   990
         Width           =   1680
      End
      Begin VB.TextBox TxtResultadoAcum 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   3420
         MaxLength       =   12
         TabIndex        =   11
         Top             =   1395
         Width           =   1680
      End
      Begin VB.TextBox TxtDifConversion 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   8415
         MaxLength       =   12
         TabIndex        =   10
         Top             =   1350
         Width           =   1680
      End
      Begin VB.TextBox TxtAjustePatrimonio 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   3420
         MaxLength       =   12
         TabIndex        =   9
         Top             =   1785
         Width           =   1680
      End
      Begin VB.TextBox TxtResultadoNetoEjer 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   8415
         MaxLength       =   12
         TabIndex        =   8
         Top             =   1725
         Width           =   1680
      End
      Begin VB.TextBox TxtExcedenteRevaluacion 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   3420
         MaxLength       =   12
         TabIndex        =   7
         Top             =   2145
         Width           =   1680
      End
      Begin VB.TextBox TxtResultadoEjer 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   8415
         MaxLength       =   12
         TabIndex        =   6
         Top             =   2085
         Width           =   1680
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Acciones de Inversión :"
         Height          =   195
         Left            =   6645
         TabIndex        =   39
         Top             =   345
         Width           =   1665
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Capital Adicional :"
         Height          =   195
         Left            =   2010
         TabIndex        =   29
         Top             =   705
         Width           =   1260
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Capital :"
         Height          =   195
         Left            =   2700
         TabIndex        =   28
         Top             =   315
         Width           =   570
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Resultados no Realizados :"
         Height          =   195
         Left            =   6375
         TabIndex        =   27
         Top             =   720
         Width           =   1935
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         Caption         =   "Reservas Legales :"
         Height          =   195
         Left            =   1905
         TabIndex        =   26
         Top             =   1095
         Width           =   1365
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Otras Reservas :"
         Height          =   195
         Left            =   7125
         TabIndex        =   25
         Top             =   1065
         Width           =   1185
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Resultados Acumulados :"
         Height          =   195
         Left            =   1470
         TabIndex        =   24
         Top             =   1470
         Width           =   1800
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Diferencias de Conversión :"
         Height          =   195
         Left            =   6360
         TabIndex        =   23
         Top             =   1425
         Width           =   1950
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Ajuste al Patrimonio :"
         Height          =   195
         Left            =   1800
         TabIndex        =   22
         Top             =   1845
         Width           =   1470
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Resultado Neto del Ejercicio :"
         Height          =   195
         Left            =   6210
         TabIndex        =   21
         Top             =   1830
         Width           =   2100
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Excedente de Revaluación :"
         Height          =   195
         Left            =   1245
         TabIndex        =   20
         Top             =   2205
         Width           =   2025
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "Resultado del Ejercicio  :"
         Height          =   195
         Left            =   6555
         TabIndex        =   19
         Top             =   2160
         Width           =   1755
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         Caption         =   "Estado de la Operación :"
         Height          =   195
         Left            =   1590
         TabIndex        =   18
         Top             =   2640
         Width           =   1755
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00404040&
      Height          =   3735
      Left            =   90
      TabIndex        =   33
      Top             =   4200
      Width           =   12405
      Begin GridEX20.GridEX DatosDetalle 
         Height          =   3195
         Left            =   120
         TabIndex        =   34
         Top             =   360
         Width           =   12165
         _ExtentX        =   21458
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
         Column(1)       =   "FrmEstadoCambiosPatrimonioNeto.frx":0000
         Column(2)       =   "FrmEstadoCambiosPatrimonioNeto.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "FrmEstadoCambiosPatrimonioNeto.frx":016C
         FormatStyle(2)  =   "FrmEstadoCambiosPatrimonioNeto.frx":02A4
         FormatStyle(3)  =   "FrmEstadoCambiosPatrimonioNeto.frx":0354
         FormatStyle(4)  =   "FrmEstadoCambiosPatrimonioNeto.frx":0408
         FormatStyle(5)  =   "FrmEstadoCambiosPatrimonioNeto.frx":04E0
         FormatStyle(6)  =   "FrmEstadoCambiosPatrimonioNeto.frx":0598
         ImageCount      =   0
         PrinterProperties=   "FrmEstadoCambiosPatrimonioNeto.frx":0678
      End
   End
End
Attribute VB_Name = "Frm031900EstadoCambiosPatrimonioNeto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CboAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    CboMes.SetFocus
End If
End Sub

Private Sub CboCodCatalogo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        CboCodRubroEF.SetFocus
    End If
End Sub

Private Sub CboCodRubroEF_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Selecciona_Control(TxtCapital)
    End If
End Sub

Private Sub CboEOp_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    CmdGrabar.SetFocus
End If
End Sub

Private Sub CboMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    CboCodCatalogo.SetFocus
End If
End Sub

Private Sub CmdEliminar_Click()
   If ValidandoTextBox(Frm031900EstadoCambiosPatrimonioNeto) = True Then

            If MsgBox("Esta Seguro de Eliminar el Registro ?", vbQuestion + vbYesNo, "Eliminar") = vbYes Then
                Call EliminarRegistro
            End If
    End If
End Sub

Private Sub CmdGrabar_Click()
    If ValidandoTextBox(Frm031900EstadoCambiosPatrimonioNeto) = True Then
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

Call Exportar_Excel("procCN_PLE_031900_Consultar", Ano, MES, Me.Caption)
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
    If CboCodCatalogo.Enabled = True Then CboCodCatalogo.SetFocus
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

'table 22
Call Carga_TblaCon2Campos(CboCodCatalogo, "CN_Ple_CatalogoEF", "CodCatEF", "Descripcion")
'table 34
Call Carga_TblaCon2Campos(CboCodRubroEF, "CN_Ple_RubrosEF", "CodRubrosEF", "Descripcion")

Call CargarDatos("procCN_PLE_031900_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
Call Entorno

End Sub

Private Function GuardarDatos() As Boolean
    On Error GoTo SALTO_ERROR
    
    Dim Cod_Catalogo As String
    Dim Cod_Rubro_EstadoFina As String
    Dim Capital As Double
    Dim Acciones_Inversion As Double
    Dim Capital_Adicional As Double
    Dim Resul_No_Realizado As Double
    Dim Reservas_Legales As Double
    Dim Otras_Reservas As Double
    Dim Resul_Acumulados As Double
    Dim Dife_Conversion As Double
    Dim Ajus_Patrimonio As Double
    Dim Resul_Neto_Ejercicio As Double
    Dim Excede_Revaluacion As Double
    Dim Resul_Ejercicio As Double
    Dim EstadoOP As String
        
        
    Cod_Catalogo = Left(CboCodCatalogo, InStr(CboCodCatalogo, " ") - 1)
    Cod_Rubro_EstadoFina = Left(CboCodRubroEF, InStr(CboCodRubroEF, " ") - 1)
    Capital = CDbl(TxtCapital.Text)
    Acciones_Inversion = CDbl(TxtAccionesInversion.Text)
    Capital_Adicional = CDbl(TxtCapitalAdicionar.Text)
    Resul_No_Realizado = CDbl(TxtResultadosNoRealizados.Text)
    Reservas_Legales = CDbl(TxtReservasLegales.Text)
    Otras_Reservas = CDbl(TxtOtrasReservas.Text)
    Resul_Acumulados = CDbl(TxtResultadoAcum.Text)
    Dife_Conversion = CDbl(TxtDifConversion.Text)
    Ajus_Patrimonio = CDbl(TxtAjustePatrimonio.Text)
    Resul_Neto_Ejercicio = CDbl(TxtResultadoNetoEjer.Text)
    Excede_Revaluacion = CDbl(TxtExcedenteRevaluacion.Text)
    Resul_Ejercicio = CDbl(TxtResultadoEjer.Text)
        
    EstadoOP = Left(CboEOp.Text, InStr(CboEOp.Text, " ") - 1)
                                                                    
            
    strSQL = "EXEC procCN_PLE_031900_Grabar '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "', '" & Cod_Catalogo & "','" & Cod_Rubro_EstadoFina & "','" & Capital & "','" & Acciones_Inversion & "','" & Capital_Adicional & "','" & Resul_No_Realizado & "','" & Reservas_Legales & "','" & Otras_Reservas & "','" & Resul_Acumulados & "','" & Dife_Conversion & "','" & Ajus_Patrimonio & "','" & Resul_Neto_Ejercicio & "','" & Excede_Revaluacion & "','" & Resul_Ejercicio & "','" & EstadoOP & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    GuardarDatos = True
    
    Call CargarDatos("procCN_PLE_031900_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
    Call Entorno
    Call Limpiar(Frm031900EstadoCambiosPatrimonioNeto)

    If CboAno.Enabled = True Then CboAno.SetFocus
    Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    GuardarDatos = False
End Function

Private Function EliminarRegistro() As Boolean
    On Error GoTo SALTO_ERROR
                            
    Dim Cod_Catalogo As String
    Dim Cod_Rubro_EstadoFina As String
                
                
    Cod_Catalogo = Left(CboCodCatalogo, InStr(CboCodCatalogo, " ") - 1)
    Cod_Rubro_EstadoFina = Left(CboCodRubroEF, InStr(CboCodRubroEF, " ") - 1)
    
    
    strSQL = "EXEC procCN_PLE_031900_ELIMINAR '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "', '" & Cod_Catalogo & "','" & Cod_Rubro_EstadoFina & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    EliminarRegistro = True
    
    Call CargarDatos("procCN_PLE_031900_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
    Call Entorno
    Call Limpiar(Frm031900EstadoCambiosPatrimonioNeto)

      Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    EliminarRegistro = False
End Function

Public Sub Mostrar_Datos_Grilla()
    With DatosDetalle
     Dim Ncharter As Integer
            'TxtPorceTotaParticipacion.Text = Format(.Value(.Columns("Porce_Total_Acciones").Index), "###,###.#######0")
                                                                                                                            
           Call Buscar_Dato_Combo(2, CboCodCatalogo, .Value(.Columns("Cod_Catalogo").Index))
           Ncharter = Len(Trim(Left(CboCodRubroEF, InStr(CboCodRubroEF, " ") - 1)))
           Call Buscar_Dato_Combo(Ncharter, CboCodRubroEF, .Value(.Columns("Cod_Rubro_EstadoFina").Index))
            
            
           TxtCapital.Text = Format(.Value(.Columns("Capital").Index), "###,###.#0")
           TxtAccionesInversion.Text = Format(.Value(.Columns("Acciones_Inversion").Index), "###,###.#0")
           TxtCapitalAdicionar.Text = Format(.Value(.Columns("Capital_Adicional").Index), "###,###.#0")
           TxtResultadosNoRealizados.Text = Format(.Value(.Columns("Resul_No_Realizado").Index), "###,###.#0")
           TxtReservasLegales.Text = Format(.Value(.Columns("Reservas_Legales").Index), "###,###.#0")
           TxtOtrasReservas.Text = Format(.Value(.Columns("Otras_Reservas").Index), "###,###.#0")
           TxtResultadoAcum.Text = Format(.Value(.Columns("Resul_Acumulados").Index), "###,###.#0")
           TxtDifConversion.Text = Format(.Value(.Columns("Dife_Conversion").Index), "###,###.#0")
           TxtAjustePatrimonio.Text = Format(.Value(.Columns("Ajus_Patrimonio").Index), "###,###.#0")
           TxtResultadoNetoEjer.Text = Format(.Value(.Columns("Resul_Neto_Ejercicio").Index), "###,###.#0")
           TxtExcedenteRevaluacion.Text = Format(.Value(.Columns("Excede_Revaluacion").Index), "###,###.#0")
           TxtResultadoEjer.Text = Format(.Value(.Columns("Resul_Ejercicio").Index), "###,###.#0")
            
            Call Buscar_Dato_Combo(1, CboEOp, .Value(.Columns("Est_Operacion").Index))
    End With
            
End Sub

Public Sub Entorno()
    With DatosDetalle
            .Columns("Ano").Width = 500
            .Columns("Ano").Caption = "Ano"
            
            .Columns("Mes").Width = 500
            .Columns("Mes").Caption = "Mes"
            
           .Columns("Cod_Catalogo").Width = 1000
           .Columns("Cod_Catalogo").Caption = "Cod. Catalogo"
           .Columns("DescriCatalogo").Width = 1500
           .Columns("DescriCatalogo").Caption = "Descri. Catalogo"
           
           .Columns("Cod_Rubro_EstadoFina").Width = 1000
           .Columns("Cod_Rubro_EstadoFina").Caption = "Cod. Rubro Estado Fina."
           .Columns("DescriRubroEstadoFina").Width = 1500
           .Columns("DescriRubroEstadoFina").Caption = "Descri. Rubro Estado Fina."
                                                       
           .Columns("Capital").Width = 1200
           .Columns("Capital").Caption = "Capital"
           .Columns("Capital").TextAlignment = jgexAlignRight
           
           .Columns("Acciones_Inversion").Width = 1200
           .Columns("Acciones_Inversion").Caption = "Acciones Inversion"
           .Columns("Acciones_Inversion").TextAlignment = jgexAlignRight
           
           .Columns("Capital_Adicional").Width = 1200
           .Columns("Capital_Adicional").Caption = "Capital Adicional"
           .Columns("Capital_Adicional").TextAlignment = jgexAlignRight
           
           .Columns("Resul_No_Realizado").Width = 1200
           .Columns("Resul_No_Realizado").Caption = "Resul. No Realizado"
           .Columns("Resul_No_Realizado").TextAlignment = jgexAlignRight
           
           .Columns("Reservas_Legales").Width = 1200
           .Columns("Reservas_Legales").Caption = "Reservas Legales"
           .Columns("Reservas_Legales").TextAlignment = jgexAlignRight
           
           .Columns("Otras_Reservas").Width = 1200
           .Columns("Otras_Reservas").Caption = "Otras Reservas"
           .Columns("Otras_Reservas").TextAlignment = jgexAlignRight
           
           .Columns("Resul_Acumulados").Width = 1200
           .Columns("Resul_Acumulados").Caption = "Resul. Acumulados"
           .Columns("Resul_Acumulados").TextAlignment = jgexAlignRight
           
           .Columns("Dife_Conversion").Width = 1200
           .Columns("Dife_Conversion").Caption = "Dif. Conversion"
           .Columns("Dife_Conversion").TextAlignment = jgexAlignRight
           
           .Columns("Ajus_Patrimonio").Width = 1200
           .Columns("Ajus_Patrimonio").Caption = "Ajuste Patrimonio "
           .Columns("Ajus_Patrimonio").TextAlignment = jgexAlignRight
           
           .Columns("Resul_Neto_Ejercicio").Width = 1200
           .Columns("Resul_Neto_Ejercicio").Caption = "Resul. Neto Ejercicio"
           .Columns("Resul_Neto_Ejercicio").TextAlignment = jgexAlignRight
           
           .Columns("Excede_Revaluacion").Width = 1200
           .Columns("Excede_Revaluacion").Caption = "Exced. Revaluacion"
           .Columns("Excede_Revaluacion").TextAlignment = jgexAlignRight
           
           .Columns("Resul_Ejercicio").Width = 1200
           .Columns("Resul_Ejercicio").Caption = "Resul. Ejercicio"
           .Columns("Resul_Ejercicio").TextAlignment = jgexAlignRight
           
           .Columns("Est_Operacion").Width = 1200
           .Columns("Est_Operacion").Caption = "Cod. Estado Operacion"
           .Columns("Est_Operacion").TextAlignment = jgexAlignRight
           
           .Columns("Est_Operacion").Width = 500
           .Columns("Est_Operacion").Caption = "EO"
           .Columns("DescriEO").Width = 1400
           .Columns("DescriEO").Caption = "Estado Operación"
           
    End With
End Sub

Private Sub TxtAccionesInversion_KeyPress(KeyAscii As Integer)
    KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtAccionesInversion.Text) = "" Then
            MsgBox "Ingrese Acciones de Inversión ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtAccionesInversion)
        Else
            Call Selecciona_Control(TxtCapitalAdicionar)
        End If
    End If
End Sub

Private Sub TxtAccionesInversion_LostFocus()
    Call Formato_2Decimales(TxtAccionesInversion)
End Sub

Private Sub TxtAjustePatrimonio_KeyPress(KeyAscii As Integer)
KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtAjustePatrimonio.Text) = "" Then
            MsgBox "Ingrese Ajuste al Patrimonio ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtAjustePatrimonio)
        Else
            Call Selecciona_Control(TxtResultadoNetoEjer)
        End If
    End If

End Sub

Private Sub TxtAjustePatrimonio_LostFocus()
    Call Formato_2Decimales(TxtAjustePatrimonio)
End Sub

Private Sub TxtCapital_KeyPress(KeyAscii As Integer)
    KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtCapital.Text) = "" Then
            MsgBox "Ingrese Capital ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtCapital)
        Else
            Call Selecciona_Control(TxtAccionesInversion)
        End If
    End If
End Sub

Private Sub TxtCapital_LostFocus()
Call Formato_2Decimales(TxtCapital)
End Sub

Private Sub TxtCapitalAdicionar_KeyPress(KeyAscii As Integer)
    KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtCapitalAdicionar.Text) = "" Then
            MsgBox "Ingrese Capital Adicional ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtCapitalAdicionar)
        Else
            Call Selecciona_Control(TxtResultadosNoRealizados)
        End If
    End If
End Sub

Private Sub TxtCapitalAdicionar_LostFocus()
Call Formato_2Decimales(TxtCapitalAdicionar)
End Sub

Private Sub TxtDifConversion_KeyPress(KeyAscii As Integer)
KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtDifConversion.Text) = "" Then
            MsgBox "Ingrese Diferencia de Conversión ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtDifConversion)
        Else
            Call Selecciona_Control(TxtAjustePatrimonio)
        End If
    End If
End Sub

Private Sub TxtDifConversion_LostFocus()
    Call Formato_2Decimales(TxtDifConversion)
End Sub

Private Sub TxtExcedenteRevaluacion_KeyPress(KeyAscii As Integer)
KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtExcedenteRevaluacion.Text) = "" Then
            MsgBox "Ingrese Excedente de Revaluación ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtExcedenteRevaluacion)
        Else
            Call Selecciona_Control(TxtResultadoEjer)
        End If
    End If

End Sub

Private Sub TxtExcedenteRevaluacion_LostFocus()
    Call Formato_2Decimales(TxtExcedenteRevaluacion)
End Sub

Private Sub TxtOtrasReservas_KeyPress(KeyAscii As Integer)
KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtOtrasReservas.Text) = "" Then
            MsgBox "Ingrese Otras Reservas ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtOtrasReservas)
        Else
            Call Selecciona_Control(TxtResultadoAcum)
        End If
    End If
End Sub

Private Sub TxtOtrasReservas_LostFocus()
    Call Formato_2Decimales(TxtOtrasReservas)
End Sub

Private Sub TxtReservasLegales_KeyPress(KeyAscii As Integer)
KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtReservasLegales.Text) = "" Then
            MsgBox "Ingrese Reservas Legales ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtReservasLegales)
        Else
            Call Selecciona_Control(TxtOtrasReservas)
        End If
    End If
End Sub

Private Sub TxtReservasLegales_LostFocus()
    Call Formato_2Decimales(TxtReservasLegales)
End Sub

Private Sub TxtResultadoAcum_KeyPress(KeyAscii As Integer)
KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtResultadoAcum.Text) = "" Then
            MsgBox "Ingrese Resultados Acumulados ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtResultadoAcum)
        Else
            Call Selecciona_Control(TxtDifConversion)
        End If
    End If

End Sub

Private Sub TxtResultadoAcum_LostFocus()
    Call Formato_2Decimales(TxtResultadoAcum)
End Sub

Private Sub TxtResultadoEjer_KeyPress(KeyAscii As Integer)
KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtResultadoEjer.Text) = "" Then
            MsgBox "Ingrese Resultado del Ejercicio ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtResultadoEjer)
        Else
            CboEOp.SetFocus
        End If
    End If

End Sub

Private Sub TxtResultadoEjer_LostFocus()
    Call Formato_2Decimales(TxtResultadoEjer)
End Sub

Private Sub TxtResultadoNetoEjer_KeyPress(KeyAscii As Integer)
KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtResultadoNetoEjer.Text) = "" Then
            MsgBox "Ingrese Resultado Neto del Ejercicio ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtResultadoNetoEjer)
        Else
            Call Selecciona_Control(TxtExcedenteRevaluacion)
        End If
    End If

End Sub

Private Sub TxtResultadoNetoEjer_LostFocus()
    Call Formato_2Decimales(TxtResultadoNetoEjer)
End Sub

Private Sub TxtResultadosNoRealizados_KeyPress(KeyAscii As Integer)
KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtResultadosNoRealizados.Text) = "" Then
            MsgBox "Ingrese ResultadosNo Realizados ", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtResultadosNoRealizados)
        Else
            Call Selecciona_Control(TxtReservasLegales)
        End If
    End If
End Sub

Private Sub TxtResultadosNoRealizados_LostFocus()
    Call Formato_2Decimales(TxtResultadosNoRealizados)
End Sub
