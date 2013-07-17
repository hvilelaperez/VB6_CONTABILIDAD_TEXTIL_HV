VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form Frm032500EstadoFlujoEfectivoMIndirecto 
   Caption         =   "3.25 LIBRO DE INVENTARIOS Y BALANCES - ESTADO DE FLUJOS DE EFECTIVO - MÉTODO INDIRECTO"
   ClientHeight    =   7710
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   13200
   LinkTopic       =   "Form1"
   ScaleHeight     =   7710
   ScaleWidth      =   13200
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
      Height          =   615
      Left            =   4515
      TabIndex        =   21
      Top             =   7005
      Width           =   1485
   End
   Begin VB.Frame Frame1 
      Height          =   2070
      Left            =   120
      TabIndex        =   1
      Top             =   30
      Width           =   12975
      Begin VB.ComboBox CboCodCatalogo 
         Height          =   315
         Left            =   2940
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   960
         Width           =   8550
      End
      Begin VB.ComboBox CboCodRubroEF 
         Height          =   315
         Left            =   2940
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   1440
         Width           =   8550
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
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 34"
         Height          =   195
         Left            =   11490
         TabIndex        =   10
         Top             =   1515
         Width           =   630
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 22"
         Height          =   195
         Left            =   11490
         TabIndex        =   9
         Top             =   1005
         Width           =   630
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Código del Rubro Estado Financiero :"
         Height          =   195
         Left            =   255
         TabIndex        =   8
         Top             =   1455
         Width           =   2640
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Año :"
         Height          =   195
         Left            =   2505
         TabIndex        =   7
         Top             =   360
         Width           =   375
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Código del Catálogo :"
         Height          =   195
         Left            =   1395
         TabIndex        =   6
         Top             =   990
         Width           =   1515
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mes :"
         Height          =   195
         Left            =   4335
         TabIndex        =   5
         Top             =   360
         Width           =   390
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
      Height          =   600
      Left            =   2595
      TabIndex        =   18
      Top             =   7020
      Width           =   1485
   End
   Begin VB.Frame Frame2 
      Height          =   1785
      Left            =   120
      TabIndex        =   13
      Top             =   1995
      Width           =   12975
      Begin VB.ComboBox CboEOp 
         Height          =   315
         Left            =   2925
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   930
         Width           =   8625
      End
      Begin VB.TextBox TxtSaldoRubroContable 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   2925
         MaxLength       =   12
         TabIndex        =   14
         Top             =   435
         Width           =   1680
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         Caption         =   "Estado Operacion :"
         Height          =   195
         Left            =   1455
         TabIndex        =   17
         Top             =   975
         Width           =   1365
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Saldo del Rubro Contable :"
         Height          =   195
         Left            =   915
         TabIndex        =   16
         Top             =   495
         Width           =   1905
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
      Left            =   735
      TabIndex        =   12
      Top             =   7020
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
      Left            =   6690
      TabIndex        =   11
      Top             =   7020
      Width           =   1485
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00404040&
      Height          =   3990
      Left            =   120
      TabIndex        =   19
      Top             =   2955
      Width           =   12975
      Begin GridEX20.GridEX DatosDetalle 
         Height          =   3465
         Left            =   105
         TabIndex        =   20
         Top             =   360
         Width           =   12750
         _ExtentX        =   22490
         _ExtentY        =   6112
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "FrmEstadoFlujoEfectivoMIndirecto.frx":0000
         Column(2)       =   "FrmEstadoFlujoEfectivoMIndirecto.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "FrmEstadoFlujoEfectivoMIndirecto.frx":016C
         FormatStyle(2)  =   "FrmEstadoFlujoEfectivoMIndirecto.frx":02A4
         FormatStyle(3)  =   "FrmEstadoFlujoEfectivoMIndirecto.frx":0354
         FormatStyle(4)  =   "FrmEstadoFlujoEfectivoMIndirecto.frx":0408
         FormatStyle(5)  =   "FrmEstadoFlujoEfectivoMIndirecto.frx":04E0
         FormatStyle(6)  =   "FrmEstadoFlujoEfectivoMIndirecto.frx":0598
         ImageCount      =   0
         PrinterProperties=   "FrmEstadoFlujoEfectivoMIndirecto.frx":0678
      End
   End
End
Attribute VB_Name = "Frm032500EstadoFlujoEfectivoMIndirecto"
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
        Call Selecciona_Control(TxtSaldoRubroContable)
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
   If ValidandoTextBox(Frm032500EstadoFlujoEfectivoMIndirecto) = True Then

            If MsgBox("Esta Seguro de Eliminar el Registro ?", vbQuestion + vbYesNo, "Eliminar") = vbYes Then
                Call EliminarRegistro
            End If
    End If
End Sub

Private Sub CmdGrabar_Click()
    If ValidandoTextBox(Frm032500EstadoFlujoEfectivoMIndirecto) = True Then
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

Call Exportar_Excel("procCN_PLE_032500_Consultar", Ano, MES, Me.Caption)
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

Call CargarDatos("procCN_PLE_032500_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
Call Entorno

End Sub

Private Sub TxtSaldoRubroContable_KeyPress(KeyAscii As Integer)
 KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtSaldoRubroContable.Text) = "" Then
            MsgBox "Ingrese Saldo Rubro Contable", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtSaldoRubroContable)
        Else
            CboEOp.SetFocus
        End If
    End If
End Sub
Private Function GuardarDatos() As Boolean
    On Error GoTo SALTO_ERROR
        
    Dim Cod_Catalogo As String
    Dim Cod_Rubro_EstadoFina As String
    Dim Saldo_Rubro_Contable As Double
    Dim EstadoOP  As String
    
    
     Cod_Catalogo = Left(CboCodCatalogo, InStr(CboCodCatalogo, " ") - 1)
     Cod_Rubro_EstadoFina = Left(CboCodRubroEF, InStr(CboCodRubroEF, " ") - 1)
     Saldo_Rubro_Contable = CDbl(TxtSaldoRubroContable.Text)
             
     EstadoOP = Left(CboEOp.Text, InStr(CboEOp.Text, " ") - 1)
        
    strSQL = "EXEC procCN_PLE_032500_Grabar '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "', '" & Cod_Catalogo & "','" & Cod_Rubro_EstadoFina & "','" & Saldo_Rubro_Contable & "','" & EstadoOP & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    GuardarDatos = True
    
    Call CargarDatos("procCN_PLE_032500_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
    Call Entorno
    Call Limpiar(Frm032500EstadoFlujoEfectivoMIndirecto)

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
                
    Cod_Catalogo = Left(Trim(CboCodCatalogo), InStr(CboCodCatalogo, " ") - 1)
    Cod_Rubro_EstadoFina = Left(Trim(CboCodRubroEF), InStr(CboCodRubroEF, " ") - 1)
    
        
    strSQL = "EXEC procCN_PLE_032500_ELIMINAR '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "', '" & Cod_Catalogo & "','" & Cod_Rubro_EstadoFina & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    EliminarRegistro = True
    
    Call CargarDatos("procCN_PLE_032500_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
    Call Entorno
    Call Limpiar(Frm032500EstadoFlujoEfectivoMIndirecto)

      Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    EliminarRegistro = False
End Function

Public Sub Mostrar_Datos_Grilla()
Dim Ncharter As Integer
    With DatosDetalle
                                                                                                           
            Call Buscar_Dato_Combo(2, CboCodCatalogo, .Value(.Columns("Cod_Catalogo").Index))
            
            Ncharter = Len(.Value(.Columns("Cod_Rubro_EstadoFina").Index))
            Call Buscar_Dato_Combo(Ncharter, CboCodRubroEF, .Value(.Columns("Cod_Rubro_EstadoFina").Index))
            
            TxtSaldoRubroContable.Text = Format(.Value(.Columns("Saldo_Rubro_Contable").Index), "###,###.#0")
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
           .Columns("Cod_Catalogo").Caption = "Cod_Catalogo"
           .Columns("DescriCatalogo").Width = 2500
           .Columns("DescriCatalogo").Caption = "Descripción Catalogo"
                     
           .Columns("Cod_Rubro_EstadoFina").Width = 1000
           .Columns("Cod_Rubro_EstadoFina").Caption = "Codigo REF."
           .Columns("DescriCodREF").Width = 2500
           .Columns("DescriCodREF").Caption = "Descripción Rubro Estado Financiero"
                                   
           .Columns("Saldo_Rubro_Contable").Width = 1300
           .Columns("Saldo_Rubro_Contable").Caption = "Saldo Rubro Contable"
           .Columns("Saldo_Rubro_Contable").TextAlignment = jgexAlignRight
                      
                       
           .Columns("Est_Operacion").Width = 500
           .Columns("Est_Operacion").Caption = "EO"
           .Columns("DescriEO").Width = 2500
           .Columns("DescriEO").Caption = "Estado Operación"
    End With
End Sub

Private Sub TxtSaldoRubroContable_LostFocus()
    Call Formato_2Decimales(TxtSaldoRubroContable)
End Sub

