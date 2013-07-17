VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form Frm031602SaldoParticipacion 
   Caption         =   "3.16.2 ESTRUCTURA DE LA PARTICIPACIÓN ACCIONARIA O DE PARTICIPACIONES SOCIALES"
   ClientHeight    =   8010
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   13215
   LinkTopic       =   "Form1"
   ScaleHeight     =   8010
   ScaleWidth      =   13215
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
      Height          =   645
      Left            =   4275
      TabIndex        =   28
      Top             =   7275
      Width           =   1485
   End
   Begin VB.Frame Frame1 
      Height          =   1905
      Left            =   75
      TabIndex        =   1
      Top             =   -15
      Width           =   13035
      Begin VB.ComboBox CboMes 
         Height          =   315
         Left            =   4770
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   270
         Width           =   1620
      End
      Begin VB.ComboBox CboAno 
         Height          =   315
         Left            =   2970
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   270
         Width           =   1140
      End
      Begin VB.ComboBox CboTipDocIdentidad 
         Height          =   315
         Left            =   2970
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   900
         Width           =   4725
      End
      Begin VB.TextBox TxtNumDocumento 
         Height          =   330
         Left            =   2970
         MaxLength       =   15
         TabIndex        =   2
         Top             =   1305
         Width           =   2295
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mes :"
         Height          =   195
         Left            =   4335
         TabIndex        =   9
         Top             =   360
         Width           =   390
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Documento Identidad :"
         Height          =   195
         Left            =   675
         TabIndex        =   8
         Top             =   960
         Width           =   2205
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
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Número de Documento :"
         Height          =   195
         Left            =   1140
         TabIndex        =   6
         Top             =   1380
         Width           =   1740
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 2"
         Height          =   195
         Left            =   7680
         TabIndex        =   5
         Top             =   960
         Width           =   540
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
      Left            =   6615
      TabIndex        =   24
      Top             =   7320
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
      Left            =   2370
      TabIndex        =   23
      Top             =   7320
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
      Left            =   660
      TabIndex        =   22
      Top             =   7320
      Width           =   1485
   End
   Begin VB.Frame Frame2 
      Height          =   2370
      Left            =   75
      TabIndex        =   10
      Top             =   1785
      Width           =   13035
      Begin VB.ComboBox CboCodTipAcciones 
         Height          =   315
         Left            =   2985
         Style           =   2  'Dropdown List
         TabIndex        =   25
         Top             =   225
         Width           =   4725
      End
      Begin VB.TextBox TxtApellidosRazonSocial 
         Height          =   330
         Left            =   2970
         MaxLength       =   100
         TabIndex        =   14
         Top             =   645
         Width           =   8100
      End
      Begin VB.TextBox TxtNumAcciones 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   2970
         MaxLength       =   12
         TabIndex        =   13
         Top             =   1035
         Width           =   1680
      End
      Begin VB.TextBox TxtPorceTotaParticipacion 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   2970
         MaxLength       =   24
         TabIndex        =   12
         Top             =   1425
         Width           =   1695
      End
      Begin VB.ComboBox CboEOp 
         Height          =   315
         Left            =   2970
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   1815
         Width           =   8130
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "%"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   4680
         TabIndex        =   27
         Top             =   1485
         Width           =   150
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 16"
         Height          =   195
         Left            =   7755
         TabIndex        =   26
         Top             =   285
         Width           =   630
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Número de Acciones :"
         Height          =   195
         Left            =   1365
         TabIndex        =   19
         Top             =   1110
         Width           =   1575
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Código de los Tipos de Acciones :"
         Height          =   195
         Left            =   525
         TabIndex        =   18
         Top             =   285
         Width           =   2415
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Apellidos y Nombres o Razón Social :"
         Height          =   195
         Left            =   300
         TabIndex        =   17
         Top             =   705
         Width           =   2640
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Porcentaje Total de Participación :"
         Height          =   195
         Left            =   495
         TabIndex        =   16
         Top             =   1485
         Width           =   2445
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         Caption         =   "Estado Operacion :"
         Height          =   195
         Left            =   1575
         TabIndex        =   15
         Top             =   1860
         Width           =   1365
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00404040&
      Height          =   3810
      Left            =   75
      TabIndex        =   20
      Top             =   3330
      Width           =   13035
      Begin GridEX20.GridEX DatosDetalle 
         Height          =   3285
         Left            =   120
         TabIndex        =   21
         Top             =   360
         Width           =   12810
         _ExtentX        =   22595
         _ExtentY        =   5794
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "FrmSaldoParticipacion.frx":0000
         Column(2)       =   "FrmSaldoParticipacion.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "FrmSaldoParticipacion.frx":016C
         FormatStyle(2)  =   "FrmSaldoParticipacion.frx":02A4
         FormatStyle(3)  =   "FrmSaldoParticipacion.frx":0354
         FormatStyle(4)  =   "FrmSaldoParticipacion.frx":0408
         FormatStyle(5)  =   "FrmSaldoParticipacion.frx":04E0
         FormatStyle(6)  =   "FrmSaldoParticipacion.frx":0598
         ImageCount      =   0
         PrinterProperties=   "FrmSaldoParticipacion.frx":0678
      End
   End
End
Attribute VB_Name = "Frm031602SaldoParticipacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CboAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    CboMes.SetFocus
End If
End Sub

Private Sub CboCodTipAcciones_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Selecciona_Control(TxtApellidosRazonSocial)
End If
End Sub
Private Sub CboEOp_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    CmdGrabar.SetFocus
End If
End Sub

Private Sub CboMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    CboTipDocIdentidad.SetFocus
End If
End Sub

Private Sub CboTipDocIdentidad_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Selecciona_Control(TxtNumDocumento)
End If
End Sub

Private Sub CmdEliminar_Click()
   If ValidandoTextBox(Frm031602SaldoParticipacion) = True Then

            If MsgBox("Esta Seguro de Eliminar el Registro ?", vbQuestion + vbYesNo, "Eliminar") = vbYes Then
                Call EliminarRegistro
            End If
    End If
End Sub

Private Sub CmdGrabar_Click()
    If ValidandoTextBox(Frm031602SaldoParticipacion) = True Then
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

Call Exportar_Excel("procCN_PLE_031602_Consultar", Ano, MES, Me.Caption)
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
    If CboCodTipAcciones.Enabled = True Then CboCodTipAcciones.SetFocus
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
'table 2
Call Carga_TblaCon2Campos(CboTipDocIdentidad, "CN_Ple_TipDocIden", "TipDocIden", "Descripcion")
'table 16
Call Carga_TblaCon2Campos(CboCodTipAcciones, "CN_Ple_TipoAcciones", "CodTipAcci", "Descripcion")

Call CargarDatos("procCN_PLE_031602_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
Call Entorno

End Sub

Public Sub Entorno()
    With DatosDetalle
            .Columns("Ano").Width = 500
            .Columns("Ano").Caption = "Ano"
            
            .Columns("Mes").Width = 500
            .Columns("Mes").Caption = "Mes"
                   
           .Columns("Tip_Doc_Iden_Accionista").Width = 1000
           .Columns("Tip_Doc_Iden_Accionista").Caption = "Tipo Doc. Identidad"
           .Columns("DescriTipDocIdentidad").Width = 1500
           .Columns("DescriTipDocIdentidad").Caption = "Descri. Tipo Doc. Identidad"
                     
           .Columns("Num_Doc_Iden_Accionista").Width = 1000
           .Columns("Num_Doc_Iden_Accionista").Caption = "Num. Doc. Identidad"
                                   
           .Columns("Cod_Tip_Acciones").Width = 1200
           .Columns("Cod_Tip_Acciones").Caption = "Cod. Tipo Acciones"
           .Columns("DescriTipAcciones").Width = 800
           .Columns("DescriTipAcciones").Caption = "Descripcion"
           
           .Columns("Apel_Nombre_Accionista").Width = 1500
           .Columns("Apel_Nombre_Accionista").Caption = "Apellidos_y_Nombres_o_Razón_Social_Accionista"
           
           
           .Columns("Num_Acciones_Sociales").Width = 1000
           .Columns("Num_Acciones_Sociales").Caption = "Num_Acciones_Sociales"
                      
           .Columns("Porce_Total_Acciones").Width = 1300
           .Columns("Porce_Total_Acciones").Caption = "Porce_Total_Acciones"
           .Columns("Porce_Total_Acciones").TextAlignment = jgexAlignRight
                      
                       
           .Columns("Est_Operacion").Width = 500
           .Columns("Est_Operacion").Caption = "EO"
           .Columns("DescriEO").Width = 1400
           .Columns("DescriEO").Caption = "Estado Operación"
    End With
End Sub

Private Sub TxtApellidosRazonSocial_KeyPress(KeyAscii As Integer)
KeyAscii = valida_letras(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtApellidosRazonSocial.Text) = "" Then
            MsgBox "Ingrese Apellidos o Razón Social", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtApellidosRazonSocial)
        Else
           Call Selecciona_Control(TxtNumAcciones)
        End If
    End If

End Sub

Private Sub TxtNumAcciones_KeyPress(KeyAscii As Integer)
KeyAscii = valida_letras(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtNumAcciones.Text) = "" Then
            MsgBox "Ingrese Número de Acciones", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtNumAcciones)
        Else
           Call Selecciona_Control(TxtPorceTotaParticipacion)
        End If
    End If
End Sub

Private Sub TxtNumDocumento_KeyPress(KeyAscii As Integer)
    KeyAscii = valida_letras(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtNumDocumento.Text) = "" Then
            MsgBox "Ingrese Información de Número de Documento", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtNumDocumento)
        Else
            CboCodTipAcciones.SetFocus
        End If
    End If
End Sub

Private Sub TxtPorceTotaParticipacion_KeyPress(KeyAscii As Integer)
KeyAscii = Formato_Moneda(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtPorceTotaParticipacion.Text) = "" Then
            MsgBox "Ingrese Porcentaje Total de Participación", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtPorceTotaParticipacion)
        Else
            If CDbl(TxtPorceTotaParticipacion.Text) >= 0 And CDbl(TxtPorceTotaParticipacion.Text) <= 100 Then
                CboEOp.SetFocus
            Else
                MsgBox "Porcentaje Incorrecto" & vbLf & "Debe estar en 0 O 100%", vbInformation, "Error"
                Call Selecciona_Control(TxtPorceTotaParticipacion)
                Exit Sub
            End If
        End If
    End If
End Sub
Private Function GuardarDatos() As Boolean
    On Error GoTo SALTO_ERROR
    
    Dim Tip_Doc_Iden_Accionista As String
    Dim Num_Doc_Iden_Accionista As String
    Dim Cod_Tip_Acciones As String
    Dim Apel_Nombre_Accionista As String
    Dim Num_Acciones_Sociales As String
    Dim Porce_Total_Partici_Acciones As String
    Dim Est_Operacion As String
    
    
    Tip_Doc_Iden_Accionista = Left(CboTipDocIdentidad, InStr(CboTipDocIdentidad, " ") - 1)
    Num_Doc_Iden_Accionista = TxtNumDocumento.Text
    Cod_Tip_Acciones = Left(CboCodTipAcciones, InStr(CboCodTipAcciones, " ") - 1)
    Apel_Nombre_Accionista = TxtApellidosRazonSocial.Text
    Num_Acciones_Sociales = TxtNumAcciones.Text
    Porce_Total_Partici_Acciones = TxtPorceTotaParticipacion.Text
    EstadoOP = Left(CboEOp.Text, InStr(CboEOp.Text, " ") - 1)
        
    strSQL = "EXEC procCN_PLE_031602_Grabar '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "', '" & Tip_Doc_Iden_Accionista & "','" & Num_Doc_Iden_Accionista & "','" & Cod_Tip_Acciones & "','" & Apel_Nombre_Accionista & "','" & Num_Acciones_Sociales & "','" & Porce_Total_Partici_Acciones & "','" & EstadoOP & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    GuardarDatos = True
    
    Call CargarDatos("procCN_PLE_031602_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
    Call Entorno
    Call Limpiar(Frm031602SaldoParticipacion)

    If CboAno.Enabled = True Then CboAno.SetFocus
    Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    GuardarDatos = False
End Function

Private Function EliminarRegistro() As Boolean
    On Error GoTo SALTO_ERROR
                    
    Dim Tip_Doc_Iden_Accionista As String
    Dim Num_Doc_Iden_Accionista As String
            
    Tip_Doc_Iden_Accionista = Left(Trim(CboTipDocIdentidad), InStr(CboTipDocIdentidad, " ") - 1)
    Num_Doc_Iden_Accionista = Trim(TxtNumDocumento.Text)
    
        
    strSQL = "EXEC procCN_PLE_031602_ELIMINAR '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "', '" & Tip_Doc_Iden_Accionista & "','" & Num_Doc_Iden_Accionista & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    EliminarRegistro = True
    
    Call CargarDatos("procCN_PLE_031602_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
    Call Entorno
    Call Limpiar(Frm031602SaldoParticipacion)

      Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    EliminarRegistro = False
End Function


Private Sub TxtPorceTotaParticipacion_LostFocus()
            If CDbl(TxtPorceTotaParticipacion.Text) >= 0 And CDbl(TxtPorceTotaParticipacion.Text) <= 100 Then
                TxtPorceTotaParticipacion.Text = Format(TxtPorceTotaParticipacion.Text, "###,###.#######0")
                CboEOp.SetFocus
                Exit Sub
            Else
                MsgBox "Porcentaje Incorrecto" & vbLf & "Debe estar en 0 O 100%", vbInformation, "Error"
                Call Selecciona_Control(TxtPorceTotaParticipacion)
            End If
End Sub
Public Sub Mostrar_Datos_Grilla()
    With DatosDetalle
                                                       
            Call Buscar_Dato_Combo(1, CboTipDocIdentidad, .Value(.Columns("Tip_Doc_Iden_Accionista").Index))
            TxtNumDocumento.Text = .Value(.Columns("Num_Doc_Iden_Accionista").Index)
            Call Buscar_Dato_Combo(2, CboCodTipAcciones, .Value(.Columns("Cod_Tip_Acciones").Index))
            
            TxtApellidosRazonSocial.Text = .Value(.Columns("Apel_Nombre_Accionista").Index)
            TxtNumAcciones.Text = .Value(.Columns("Num_Acciones_Sociales").Index)
            TxtPorceTotaParticipacion.Text = Format(.Value(.Columns("Porce_Total_Acciones").Index), "###,###.#######0")
                                                                                        
            Call Buscar_Dato_Combo(1, CboEOp, .Value(.Columns("Est_Operacion").Index))
                        
    End With
            
End Sub

