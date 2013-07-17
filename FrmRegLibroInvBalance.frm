VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form FrmRegLibroInvBalance 
   Caption         =   "Libro de Inventario y Balance"
   ClientHeight    =   6525
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   14445
   LinkTopic       =   "Form1"
   ScaleHeight     =   6525
   ScaleWidth      =   14445
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX GridEXDetalle 
      Height          =   3690
      Left            =   2235
      TabIndex        =   6
      Top             =   1635
      Width           =   10125
      _ExtentX        =   17859
      _ExtentY        =   6509
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmRegLibroInvBalance.frx":0000
      Column(2)       =   "FrmRegLibroInvBalance.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmRegLibroInvBalance.frx":016C
      FormatStyle(2)  =   "FrmRegLibroInvBalance.frx":02A4
      FormatStyle(3)  =   "FrmRegLibroInvBalance.frx":0354
      FormatStyle(4)  =   "FrmRegLibroInvBalance.frx":0408
      FormatStyle(5)  =   "FrmRegLibroInvBalance.frx":04E0
      FormatStyle(6)  =   "FrmRegLibroInvBalance.frx":0598
      ImageCount      =   0
      PrinterProperties=   "FrmRegLibroInvBalance.frx":0678
   End
   Begin VB.Frame Frame2 
      Height          =   885
      Left            =   885
      TabIndex        =   3
      Top             =   5490
      Width           =   12090
      Begin VB.CommandButton CmdAEMC 
         Caption         =   "Consultar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Index           =   3
         Left            =   6990
         TabIndex        =   10
         Top             =   330
         Width           =   2085
      End
      Begin VB.CommandButton CmdAEMC 
         Caption         =   "Modificar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Index           =   2
         Left            =   4830
         TabIndex        =   9
         Top             =   330
         Width           =   2085
      End
      Begin VB.CommandButton CmdAEMC 
         Caption         =   "Agregar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Index           =   0
         Left            =   510
         TabIndex        =   8
         Top             =   315
         Width           =   2085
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
         Height          =   405
         Left            =   9150
         TabIndex        =   5
         Top             =   330
         Width           =   2085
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
         Height          =   405
         Left            =   2715
         TabIndex        =   4
         Top             =   330
         Width           =   2085
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1410
      Left            =   75
      TabIndex        =   0
      Top             =   45
      Width           =   14325
      Begin VB.ComboBox CmbRegistroElectronico 
         Height          =   315
         Left            =   2040
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   585
         Width           =   12105
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Registro Electronico :"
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
         Left            =   165
         TabIndex        =   1
         Top             =   630
         Width           =   1860
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00404040&
      Height          =   4080
      Left            =   75
      TabIndex        =   7
      Top             =   1410
      Width           =   14310
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   390
      Top             =   5250
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmRegLibroInvBalance"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strSQL As String
Dim Codigo As String

Private Sub CmbRegistroElectronico_Click()
CargarDatos
End Sub

Private Sub CmdAEMC_Click(Index As Integer)
Dim Eliminar As Boolean
Dim Grabar As Boolean
Codigo = Left(CmbRegistroElectronico.Text, 6)
eTRegistro = Codigo


' Call BuscaMes_Combo(CboMes, GridEXDetalle.Value(Columns("Mes").Index))
eIndiceMes = Indice_Mes(GridEXDetalle.Value(2))
eAno = GridEXDetalle.Value(1)
If CmdAEMC(Index).Caption = "Agregar" Then
    eNewReg = True
    Eliminar = False
    Grabar = True
End If
If CmdAEMC(Index).Caption = "Modificar" Then

        If GridEXDetalle.RowCount < 1 Then
            MsgBox "No hay Información Para Modificar" & vbLf & "Verifique ....", vbInformation, Me.Caption
            Exit Sub
        End If
        eNewReg = False
        
        Eliminar = True
        Grabar = True
End If

If CmdAEMC(Index).Caption = "Consultar" Then
    eNewReg = False
    Eliminar = False
    Grabar = False
End If

If Codigo = "" Then MsgBox "No Selecciono Registro Electrónico", vbInformation, Me.Caption: Exit Sub

 Select Case Codigo
    Case "030100"
        Frm030100RegEstadoSituacionFinanciera.CmdEliminar.Visible = Eliminar
        Frm030100RegEstadoSituacionFinanciera.CmdGrabar.Visible = Grabar
        Frm030100RegEstadoSituacionFinanciera.Show 1
    Case "030200"
        Frm030200SaldoCuenta10.CmdEliminar.Visible = Eliminar
        Frm030200SaldoCuenta10.CmdGrabar.Visible = Grabar
        Frm030200SaldoCuenta10.Show 1
    Case "030300"
        Frm030300SaldoCuenta12.CmdEliminar.Visible = Eliminar
        Frm030300SaldoCuenta12.CmdGrabar.Visible = Grabar
        Frm030300SaldoCuenta12.Show 1
    Case "030400"
        Frm030400SaldoCuentas14.CmdEliminar.Visible = Eliminar
        Frm030400SaldoCuentas14.CmdGrabar.Visible = Grabar
        Frm030400SaldoCuentas14.Show 1
        
    Case "030500"
        Frm030500SaldoCuentas1617.CmdEliminar.Visible = Eliminar
        Frm030500SaldoCuentas1617.CmdGrabar.Visible = Grabar
        Frm030500SaldoCuentas1617.Show 1
        
    Case "030600"
        Frm030600SaldoCuentas19.CmdEliminar.Visible = Eliminar
        Frm030600SaldoCuentas19.CmdGrabar.Visible = Grabar
        Frm030600SaldoCuentas19.Show 1
        
    Case "030700"
        Frm030700SaldoCuenta20.CmdEliminar.Visible = Eliminar
        Frm030700SaldoCuenta20.CmdGrabar.Visible = Grabar
        Frm030700SaldoCuenta20.Show 1
    Case "030800"
        Frm030800SaldoCuentas30.CmdEliminar.Visible = Eliminar
        Frm030800SaldoCuentas30.CmdGrabar.Visible = Grabar
        Frm030800SaldoCuentas30.Show 1
        
    Case "030900"
        Frm030900SaldoCuentas34.CmdEliminar.Visible = Eliminar
        Frm030900SaldoCuentas34.CmdGrabar.Visible = Grabar
        Frm030900SaldoCuentas34.Show 1
        
    Case "031200"
        Frm031200SaldoCuentas4243.CmdEliminar.Visible = Eliminar
        Frm031200SaldoCuentas4243.CmdGrabar.Visible = Grabar
        Frm031200SaldoCuentas4243.Show 1
    
    Case "031300"
        Frm031300SaldoCuentas4647.CmdEliminar.Visible = Eliminar
        Frm031300SaldoCuentas4647.CmdGrabar.Visible = Grabar
        Frm031300SaldoCuentas4647.Show 1
    
    Case "031601"
        Frm031601SaldoCuenta50.CmdEliminar.Visible = Eliminar
        Frm031601SaldoCuenta50.CmdGrabar.Visible = Grabar
        Frm031601SaldoCuenta50.Show 1
    Case "031602"
        Frm031602SaldoParticipacion.CmdEliminar.Visible = Eliminar
        Frm031602SaldoParticipacion.CmdGrabar.Visible = Grabar
        Frm031602SaldoParticipacion.Show 1
    Case "031700"
        Frm031700BalanceComprobacion.CmdEliminar.Visible = Eliminar
        Frm031700BalanceComprobacion.CmdGrabar.Visible = Grabar
        Frm031700BalanceComprobacion.Show 1
    Case "031800"
        Frm031800EstadoFlujoEfectivo.CmdEliminar.Visible = Eliminar
        Frm031800EstadoFlujoEfectivo.CmdGrabar.Visible = Grabar
        Frm031800EstadoFlujoEfectivo.Show 1
    Case "031900"
        Frm031900EstadoCambiosPatrimonioNeto.CmdEliminar.Visible = Eliminar
        Frm031900EstadoCambiosPatrimonioNeto.CmdGrabar.Visible = Grabar
        Frm031900EstadoCambiosPatrimonioNeto.Show 1
    Case "032000"
        Frm032000EstadoResultados.CmdEliminar.Visible = Eliminar
        Frm032000EstadoResultados.CmdGrabar.Visible = Grabar
        Frm032000EstadoResultados.Show 1
    Case "032400"
        Frm032400EstadoResultadosIntegrales.CmdEliminar.Visible = Eliminar
        Frm032400EstadoResultadosIntegrales.CmdGrabar.Visible = Grabar
        Frm032400EstadoResultadosIntegrales.Show 1
    Case "032500"
        Frm032500EstadoFlujoEfectivoMIndirecto.CmdEliminar.Visible = Eliminar
        Frm032500EstadoFlujoEfectivoMIndirecto.CmdGrabar.Visible = Grabar
        Frm032500EstadoFlujoEfectivoMIndirecto.Show 1
    Case "031500"
        Frm031500SaldoCuentas3749.CmdEliminar.Visible = Eliminar
        Frm031500SaldoCuentas3749.CmdGrabar.Visible = Grabar
        Frm031500SaldoCuentas3749.Show 1
    Case "031100"
        Frm031100SaldoCuentas41.CmdEliminar.Visible = Eliminar
        Frm031100SaldoCuentas41.CmdGrabar.Visible = Grabar
        Frm031100SaldoCuentas41.Show 1
    Case Else
        MsgBox "En Construcción", vbInformation, Me.Caption
        Exit Sub
 End Select
 
 Call CargarDatos
End Sub



Private Sub CmdEliminar_Click()
If GridEXDetalle.RowCount < 1 Or GridEXDetalle.Value(1) = "" Then
    MsgBox "No hay Información Para Eliminar" & vbLf & "Verifique ....", vbInformation, Me.Caption
    Exit Sub
End If

    If MsgBox("Esta Seguro de Eliminar el Registro ?", vbQuestion + vbYesNo, Me.Caption) = vbYes Then
        Call EliminarRegistroResumen
    End If

        
        

End Sub


Private Sub CmdSalir_Click()
Unload Me
End Sub

Private Sub Form_Load()
strSQL = "Select Codigo, Nombre from CN_SUNAT_Libros_Electronicos ORDER BY CODIGO"
Call LlenaCombo(Me.CmbRegistroElectronico, strSQL, cCONNECT)
eNewReg = False
End Sub
Private Sub CargarDatos()
    On Error GoTo SALTO_ERROR
    Dim sSQL As String
    Dim oGroup As GridEX20.JSGroup
    Dim oFormat As JSFormatStyle
    Dim Codigo As String
    Dim Ano As String
    Dim MES As String
    
    Codigo = Left(CmbRegistroElectronico.Text, InStr(CmbRegistroElectronico, " ") - 1)
    'sSQL = "procCN_PLE_Libros_Electronicos_Resumen '" & Ano & "','" & Mes & "','" & Codigo & "'"
    
    GridEXDetalle.ClearFields
    sSQL = "procCN_PLE_Libros_Electronicos_Resumen '" & Ano & "','" & MES & "','" & Codigo & "'"
        Set GridEXDetalle.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)
    
    Exit Sub
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub
Private Function EliminarRegistroResumen() As Boolean
    On Error GoTo SALTO_ERROR
    Dim Ano As String
    Dim MES As String
    Dim Libro As String
    
    
     With GridEXDetalle
            Ano = .Value(.Columns("Ano").Index)
            MES = .Value(.Columns("Mes").Index)
            Libro = Trim(Left(Trim(CmbRegistroElectronico.Text), InStr(CmbRegistroElectronico.Text, " ") - 1))
            
     End With

    strSQL = "EXEC procCN_PLE_Libros_Electronicos_ELIMINAR '" & Ano & "','" & MES & "','" & Libro & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    EliminarRegistroResumen = True
    
    CargarDatos
    
      Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    EliminarRegistroResumen = False
End Function


Public Sub Entorno()
    With GridEXDetalle
            .Columns("Ano").Width = 500
            .Columns("Ano").Caption = "Ano"
            
            .Columns("Mes").Width = 500
            .Columns("Mes").Caption = "Mes"
            
            .Columns("Saldo").Width = 1200
            .Columns("Saldo").Caption = "Saldo"
            .Columns("Saldo").TextAlignment = jgexAlignRight
            

            
    End With
End Sub

