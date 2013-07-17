VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "NumBox.ocx"
Begin VB.Form Frm030400SaldoCuentas14 
   Caption         =   $"Frm030400SaldoCuentas14.frx":0000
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
      Top             =   0
      Width           =   13665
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
         Height          =   615
         Left            =   8325
         TabIndex        =   29
         Top             =   270
         Width           =   1770
      End
      Begin VB.TextBox TxtNumDocIdentidadAccionista 
         Height          =   315
         Left            =   3960
         MaxLength       =   15
         TabIndex        =   6
         Top             =   2070
         Width           =   2520
      End
      Begin VB.ComboBox CboTipoDocIdentidadAccionista 
         Height          =   315
         Left            =   3960
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   1710
         Width           =   4710
      End
      Begin VB.TextBox TxtCUO 
         Height          =   345
         Left            =   3945
         MaxLength       =   40
         TabIndex        =   4
         Top             =   930
         Width           =   2670
      End
      Begin VB.ComboBox CboMes 
         Height          =   315
         Left            =   5745
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   315
         Width           =   1620
      End
      Begin VB.ComboBox CboAno 
         Height          =   315
         Left            =   3945
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   315
         Width           =   1140
      End
      Begin VB.TextBox TxtNumCorre 
         Height          =   345
         Left            =   3960
         MaxLength       =   10
         TabIndex        =   2
         Top             =   1320
         Width           =   1875
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Número de Documento de Identidad del Accionista :"
         Height          =   195
         Left            =   225
         TabIndex        =   13
         Top             =   2115
         Width           =   3705
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabla 2"
         Height          =   195
         Left            =   8685
         TabIndex        =   12
         Top             =   1785
         Width           =   540
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Documento de Identidad del Accionista :"
         Height          =   195
         Left            =   480
         TabIndex        =   11
         Top             =   1740
         Width           =   3465
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mes :"
         Height          =   195
         Left            =   5310
         TabIndex        =   10
         Top             =   375
         Width           =   390
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cod. Unico de Operación :"
         Height          =   195
         Left            =   2025
         TabIndex        =   9
         Top             =   1020
         Width           =   1890
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Año :"
         Height          =   195
         Left            =   3480
         TabIndex        =   8
         Top             =   375
         Width           =   375
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Número Correlativo del Asiento :"
         Height          =   195
         Left            =   1665
         TabIndex        =   7
         Top             =   1365
         Width           =   2265
      End
   End
   Begin VB.Frame Frame2 
      Height          =   1815
      Left            =   60
      TabIndex        =   18
      Top             =   2475
      Width           =   13665
      Begin VB.ComboBox CboEOp 
         Height          =   315
         Left            =   3930
         Style           =   2  'Dropdown List
         TabIndex        =   21
         Top             =   1260
         Width           =   8130
      End
      Begin VB.TextBox TxtApellidoNomAccionista 
         Height          =   300
         Left            =   3930
         MaxLength       =   100
         TabIndex        =   20
         Top             =   210
         Width           =   7170
      End
      Begin VB.TextBox TxtMontoCtaCobrarAccionista 
         Alignment       =   1  'Right Justify
         Height          =   300
         Left            =   3930
         TabIndex        =   19
         Top             =   915
         Width           =   2400
      End
      Begin NumBoxProject.NumBox TxtFechaInicioOperacion 
         Height          =   300
         Left            =   3930
         TabIndex        =   27
         Top             =   570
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
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha de Inicio de Operación :"
         Height          =   195
         Left            =   1695
         TabIndex        =   28
         Top             =   585
         Width           =   2190
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Apellidos y Nombres o Razón Social del Accionista :"
         Height          =   195
         Left            =   225
         TabIndex        =   24
         Top             =   270
         Width           =   3675
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Estado Operacion :"
         Height          =   195
         Left            =   2520
         TabIndex        =   23
         Top             =   1320
         Width           =   1365
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Monto de Cada Cuenta por Cobrar de Accionista :"
         Height          =   195
         Left            =   360
         TabIndex        =   22
         Top             =   960
         Width           =   3525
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
      TabIndex        =   17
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
      Left            =   7215
      TabIndex        =   16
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
      Left            =   2745
      TabIndex        =   15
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
      Left            =   1155
      TabIndex        =   14
      Top             =   7650
      Width           =   1485
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00404040&
      Height          =   3915
      Left            =   30
      TabIndex        =   25
      Top             =   3675
      Width           =   13695
      Begin GridEX20.GridEX DatosDetalle 
         Height          =   3585
         Left            =   60
         TabIndex        =   26
         Top             =   210
         Width           =   13560
         _ExtentX        =   23918
         _ExtentY        =   6324
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm030400SaldoCuentas14.frx":009E
         Column(2)       =   "Frm030400SaldoCuentas14.frx":0166
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm030400SaldoCuentas14.frx":020A
         FormatStyle(2)  =   "Frm030400SaldoCuentas14.frx":0342
         FormatStyle(3)  =   "Frm030400SaldoCuentas14.frx":03F2
         FormatStyle(4)  =   "Frm030400SaldoCuentas14.frx":04A6
         FormatStyle(5)  =   "Frm030400SaldoCuentas14.frx":057E
         FormatStyle(6)  =   "Frm030400SaldoCuentas14.frx":0636
         ImageCount      =   0
         PrinterProperties=   "Frm030400SaldoCuentas14.frx":0716
      End
   End
End
Attribute VB_Name = "Frm030400SaldoCuentas14"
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

Private Sub CboTipoDocIdentidadAccionista_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Selecciona_Control(TxtNumDocIdentidadAccionista)
End If
End Sub

Private Sub CmdCargar_Click()
Set Formulario = Forms.Add(Me.Name)
Consulta = "SELECT Mes From CN_PLE_030400 WHERE Ano = "
eProcedimiento = "procCn_PLE_030400_Cargar"
FrmCargaInfoLibro2.CboAno.ListIndex = CboAno.ListIndex
FrmCargaInfoLibro2.CboMes.ListIndex = CboMes.ListIndex
FrmCargaInfoLibro2.CboMesF.ListIndex = 11
FrmCargaInfoLibro2.Show 1
Unload Me
End Sub

Private Sub CmdEliminar_Click()
   '°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°° VALIDAR °°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°
   If ValidandoTextBox(Frm030400SaldoCuentas14) = True Then
            If MsgBox("Esta Seguro de Eliminar el Registro ?", vbQuestion + vbYesNo, "Eliminar") = vbYes Then
                Call EliminarRegistro
            End If
   End If
End Sub

Private Sub CmdGrabar_Click()
    '°°°°°°°°°°°°°°°° VALIDAR °°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°
    If ValidandoTextBox(Frm030400SaldoCuentas14) = True Then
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

Call Exportar_Excel("procCN_PLE_030400_Consultar", Ano, MES, Me.Caption)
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
    TxtApellidoNomAccionista.SetFocus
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

Call Carga_TblaCon2Campos(CboTipoDocIdentidadAccionista, "CN_Ple_TipDocIden", "TipDocIden", "Descripcion")

Call CargarDatos("procCN_PLE_030400_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)

Call Entorno
End Sub

Private Sub TxtApellidoNomAccionista_KeyPress(KeyAscii As Integer)
    KeyAscii = valida_letras(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtApellidoNomAccionista.Text) = "" Then
            MsgBox "Ingrese Información de Apellidos y Nombres del Accionista", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtApellidoNomAccionista)
        Else
            TxtFechaInicioOperacion.SetFocus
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

Private Sub TxtFechaInicioOperacion_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then
            Call Selecciona_Control(TxtMontoCtaCobrarAccionista)
    End If
End Sub

Private Sub TxtFechaInicioOperacion_LostFocus()
    If TxtNumCorre.Enabled = True Then
        If IsDate(TxtFechaInicioOperacion.Text) = True Then
            Call Selecciona_Control(TxtMontoCtaCobrarAccionista)
        Else
            MsgBox "Ingrese Fecha Correcta .... ", vbCritical, "Falta Ingresar"
            TxtFechaInicioOperacion.SetFocus
        End If
    End If
End Sub

Private Sub TxtMontoCtaCobrarAccionista_KeyPress(KeyAscii As Integer)
    KeyAscii = Numeros_Con_Decimales(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtMontoCtaCobrarAccionista.Text) = "" Then
            MsgBox "Ingrese Información Monto Cuenta por Cobrar de Accionista", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtMontoCtaCobrarAccionista)
        Else
            CboEOp.SetFocus
        End If
    End If
End Sub

Private Sub TxtMontoCtaCobrarAccionista_LostFocus()
    TxtMontoCtaCobrarAccionista.Text = Format(TxtMontoCtaCobrarAccionista.Text, "###,###.#0")
End Sub

Private Sub TxtNumCorre_KeyPress(KeyAscii As Integer)
    KeyAscii = valida_letras(KeyAscii)

    If KeyAscii = 13 Then
        If Trim(TxtNumCorre.Text) = "" Then
            MsgBox "Ingrese Información de Número Correlativo del Asiento", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtNumCorre)
        Else
            CboTipoDocIdentidadAccionista.SetFocus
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
                                                       
           .Columns("Tip_Doc_Iden_ASP").Width = 1000
           .Columns("Tip_Doc_Iden_ASP").Caption = "Tip_Doc_Iden_ASP"
           .Columns("DescriTipDocASP").Width = 1800
           .Columns("DescriTipDocASP").Caption = "DescriTipDocASP"
                      
           .Columns("Num_Doc_Iden_ASP").Width = 1000
           .Columns("Num_Doc_Iden_ASP").Caption = "Num_Doc_Iden_ASP"
                      
           .Columns("Apel_Nombre_ASP").Width = 1500
           .Columns("Apel_Nombre_ASP").Caption = "Apel_Nombre_ASP"
           
           .Columns("Fecha_Inicio_Ope").Width = 1000
           .Columns("Fecha_Inicio_Ope").Caption = "Fecha_Inicio_Ope"
           
           .Columns("Monto_CtaCobrar_ASP").Width = 1500
           .Columns("Monto_CtaCobrar_ASP").Caption = "Monto_CtaCobrar_ASP"
           .Columns("Monto_CtaCobrar_ASP").TextAlignment = jgexAlignRight
           
           .Columns("Cod_TipDoc").Width = 1000
           .Columns("Cod_TipDoc").Caption = "Cod_TipDoc"
           .Columns("Ser_Docum").Width = 1000
           .Columns("Ser_Docum").Caption = "Ser_Docum"
           .Columns("Num_Docum").Width = 1000
           .Columns("Num_Docum").Caption = "Num_Docum"
           .Columns("Num_Correlativo").Width = 1000
           .Columns("Num_Correlativo").Caption = "Num_Docum"
                                                                                               
           .Columns("Est_Operacion").Width = 500
           .Columns("Est_Operacion").Caption = "EO"
           .Columns("DescriEO").Width = 3100
           .Columns("DescriEO").Caption = "Estado Operación"
           
    End With
End Sub

Private Sub TxtNumDocIdentidadAccionista_KeyPress(KeyAscii As Integer)
    KeyAscii = valida_letras(KeyAscii)
    If KeyAscii = 13 Then
        If Trim(TxtNumDocIdentidadAccionista.Text) = "" Then
            MsgBox "Ingrese Información de Número de Identidad de Accionista", vbCritical, "Falta Ingresar"
            Call Selecciona_Control(TxtNumDocIdentidadAccionista)
        Else
            Call Selecciona_Control(TxtApellidoNomAccionista)
        End If
    End If
End Sub
Private Function GuardarDatos() As Boolean
    On Error GoTo SALTO_ERROR
            
    Dim EstadoOP  As String
    Dim Ano As String
    Dim MES As String
    Dim TipDoc As String
    
    
    Ano = CboAno
    MES = Format(CboMes.ListIndex + 1, "00")
    TipDoc = Trim(Left(CboTipoDocIdentidadAccionista.Text, InStr(CboTipoDocIdentidadAccionista.Text, " ") - 1))
    EstadoOP = Trim(Left(CboEOp.Text, InStr(CboEOp.Text, " ") - 1))
                                                                                                                                  
    strSQL = "EXEC procCN_PLE_030400_Grabar '" & CboAno & "','" & MES & "', '" & Trim(TxtCUO.Text) & "','" & Trim(TxtNumCorre.Text) & "','" & TipDoc & "','" & Trim(TxtNumDocIdentidadAccionista.Text) & "','" & Trim(TxtApellidoNomAccionista.Text) & "','" & TxtFechaInicioOperacion.Text & "','" & CDbl(TxtMontoCtaCobrarAccionista.Text) & "','" & EstadoOP & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    GuardarDatos = True
                                                                                                                                                                                              
     Call CargarDatos("procCN_PLE_030400_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
     Call Entorno
     Call Limpiar(Frm030400SaldoCuentas14)
     

    If CboAno.Enabled = True Then CboAno.SetFocus
    Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    GuardarDatos = False
End Function

Private Function EliminarRegistro() As Boolean
    On Error GoTo SALTO_ERROR
    Dim TipDoc As String
    TipDoc = Trim(Left(CboTipoDocIdentidadAccionista.Text, InStr(CboTipoDocIdentidadAccionista.Text, " ") - 1))
     
    strSQL = "EXEC procCN_PLE_030400_ELIMINAR '" & CboAno & "','" & Format(CboMes.ListIndex + 1, "00") & "','" & Trim(TxtCUO.Text) & "','" & Trim(TxtNumCorre.Text) & "','" & Trim(TipDoc) & "','" & Trim(TxtNumDocIdentidadAccionista.Text) & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    EliminarRegistro = True

    Call CargarDatos("procCN_PLE_030400_Consultar", CboAno, Format(CboMes.ListIndex + 1, "00"), DatosDetalle)
    Call Entorno
    Call Limpiar(Frm030400SaldoCuentas14)

      Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    EliminarRegistro = False
End Function

Public Sub Mostrar_Datos_Grilla()
Dim TipDoc As String
    With DatosDetalle
    
    
           Call BuscaMes_Combo(CboMes, .Value(.Columns("Mes").Index))
           TxtCUO.Text = .Value(.Columns("Cod_Unico_Ope").Index)
           TxtNumCorre.Text = .Value(.Columns("Num_Correla").Index)
           
           TipDoc = .Value(.Columns("Tip_Doc_Iden_ASP").Index)
           Call Buscar_Dato_Combo(1, CboTipoDocIdentidadAccionista, TipDoc)
           TxtNumDocIdentidadAccionista.Text = .Value(.Columns("Num_Doc_Iden_ASP").Index)
           TxtApellidoNomAccionista.Text = .Value(.Columns("Apel_Nombre_ASP").Index)
           TxtFechaInicioOperacion.Text = .Value(.Columns("Fecha_Inicio_Ope").Index)
           TxtMontoCtaCobrarAccionista.Text = Format(.Value(.Columns("Monto_CtaCobrar_ASP").Index), "###,###.#0")

           Call Buscar_Dato_Combo(1, CboEOp, .Value(.Columns("Est_Operacion").Index))
           
           
    End With
            
End Sub

