VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmCuentaCorriente 
   Caption         =   "Cuentas"
   ClientHeight    =   2430
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7800
   LinkTopic       =   "Form1"
   ScaleHeight     =   2430
   ScaleWidth      =   7800
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TxtDes_CtaContable 
      Height          =   285
      Left            =   2640
      TabIndex        =   10
      Top             =   1320
      Width           =   5055
   End
   Begin VB.TextBox TxtCodCuenta 
      Height          =   285
      Left            =   1440
      TabIndex        =   9
      Top             =   1320
      Width           =   1215
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2640
      TabIndex        =   7
      Top             =   1800
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "0~0~IMPRIMIR~True~True~&Imprimir~0~0~1~~0~False~False~&Imprimir~~1~0~SALIR~True~True~&Salir~0~0~2~~0~False~False~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MSComCtl2.DTPicker DtpFecha 
      Height          =   375
      Left            =   1440
      TabIndex        =   0
      Top             =   480
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
      _Version        =   393216
      Format          =   18939905
      CurrentDate     =   40926
   End
   Begin VB.TextBox txtCod_Anexo 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   1815
      MaxLength       =   4
      TabIndex        =   3
      Top             =   960
      Width           =   600
   End
   Begin VB.TextBox txtDes_Anexo 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   2430
      MaxLength       =   30
      TabIndex        =   2
      Top             =   960
      Width           =   5235
   End
   Begin VB.TextBox txtCod_TipAne 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   1440
      MaxLength       =   2
      TabIndex        =   1
      Top             =   960
      Width           =   360
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label4 
      Caption         =   "Cuenta Contable :"
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   1320
      Width           =   1335
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      Caption         =   "Cuentas Corrientes - Cuentas por Cobrar Diversas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1200
      TabIndex        =   6
      Top             =   120
      Width           =   4935
   End
   Begin VB.Label Label2 
      Caption         =   "Fecha :"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   480
      Width           =   615
   End
   Begin VB.Label Label1 
      Caption         =   "Anexo :"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   960
      Width           =   615
   End
End
Attribute VB_Name = "FrmCuentaCorriente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public codigo, descripcion As String




Private Sub DtpFecha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then txtCod_TipAne.SetFocus
End Sub

Private Sub Form_Load()
    DtpFecha.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Reporte
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub txtCod_Anexo_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
        If Trim(txtCod_Anexo.Text) <> "" Then
            Call BUSCA_ANEXO(1, 1)
        End If
    End If
End Sub

Private Sub txtCod_TipAne_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
        If Trim(txtCod_TipAne.Text) <> "" Then
            Call BUSCA_TIPO_ANEXO(1, 1)
        Else
            Call BUSCA_TIPO_ANEXO(2, 1)
        End If
    End If
End Sub

Private Sub TxtCodCuenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Busca_Cuenta_Contable (1)
End Sub



Private Sub txtDes_Anexo_KeyPress(KeyAscii As Integer)

    If KeyAscii = vbKeyReturn Then
        If Trim(txtDes_Anexo.Text) <> "" Then
            If Len(Trim(txtDes_Anexo)) > 2 Then
                Call BUSCA_ANEXO(2, 1)
            Else
                Aviso "Debe ingresar al menos 3 caracteres del Nombre requerido", 1
                Exit Sub
            End If
        Else
            Aviso "Debe ingresar al menos 3 caracteres del Nombre requerido", 1
            Exit Sub
        End If
    End If
End Sub

Sub BUSCA_TIPO_ANEXO(Tipo As Integer, Ubic As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                If Ubic = 1 Then
                    strSQL = "SELECT DES_TIPANEX FROM CN_TipoAnexoContable WHERE COD_TIPANEX = '" & txtCod_TipAne.Text & "'"
                    txtCod_Anexo.SetFocus
                Else
                End If
        Case 2:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                If Ubic = 1 Then
                    oTipo.sQuery = "SELECT COD_TIPANEX as Código, DES_TIPANEX as Descripción FROM CN_TipoAnexoContable "
                Else
                End If
                oTipo.CARGAR_DATOS
                oTipo.Show 1
                If codigo <> "" Then
                    If Ubic = 1 Then
                        txtCod_TipAne.Text = Trim(codigo)
                        txtCod_Anexo.SetFocus
                    Else
                    End If
                End If
                Set oTipo = Nothing
                Set Rs = Nothing
                
    End Select

End Sub

Sub BUSCA_ANEXO(Tipo As Integer, Ubic As Integer)
Dim strSQL As String
Dim iLen As Integer
    Select Case Tipo
        Case 1:
                If Ubic = 1 Then
                    strSQL = "SELECT MIN(DATALENGTH(COD_ANXO)) FROM CN_AnexosContables"
                    iLen = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
                    txtCod_Anexo.Text = Right(Repl("0", iLen) & txtCod_Anexo, iLen)
                    
                     strSQL = "SELECT Des_Anexo FROM CN_AnexosContables WHERE Cod_TipAnEX = '" & txtCod_TipAne.Text & "' AND Cod_Anxo = '" & txtCod_Anexo.Text & "'"
                     txtDes_Anexo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                     ''''unctBuscar.SetFocus
                     TxtCodCuenta.SetFocus
                Else
                End If
        Case 2:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                If Ubic = 1 Then
                    oTipo.sQuery = "SELECT Cod_Anxo as Código, Des_Anexo as Descripción FROM CN_AnexosContables WHERE Cod_TipAnEX = '" & txtCod_TipAne.Text & "' AND Des_Anexo like '%" & Trim(txtDes_Anexo.Text) & "%'"
                Else
                End If
                oTipo.CARGAR_DATOS
                oTipo.Top = txtDes_Anexo.Top + txtDes_Anexo.Height
                oTipo.Left = txtDes_Anexo.Left
                oTipo.DGridLista.Columns(1).Width = 4000
                oTipo.Show 1
                If codigo <> "" Then
                    If Ubic = 1 Then
                        txtCod_Anexo.Text = Trim(codigo)
                        txtDes_Anexo.Text = Trim(descripcion)
                        '''FunctBuscar.SetFocus
                        TxtCodCuenta.SetFocus
                    Else
                    End If
                End If
                Set oTipo = Nothing
                Set Rs = Nothing
                
    End Select
End Sub

Private Sub Busca_Cuenta_Contable(Opcion As Integer)
    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset
    Dim strSQL As String
    
    Select Case Opcion
        Case 1: strSQL = "SELECT cod_ctacont,des_ctacont from CN_PlanContable where ano='" & Year(DtpFecha.Value) & "' and  cod_ctacont like '%" & TxtCodCuenta & "%'"
        Case 2: strSQL = "SELECT cod_ctacont,des_ctacont FROM CN_PlanContable where ano='" & Year(DtpFecha.Value) & "' and  des_ctacont like '%" & TxtDes_CtaContable & "%'"
    End Select
    
    TxtCodCuenta = "": TxtDes_CtaContable = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Caption = "Seleccionar Cuenta Contable"
        .CARGAR_DATOS
        codigo = "": descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("cod_ctacont").Index)
            descripcion = .DGridLista.Value(.DGridLista.Columns("des_ctacont").Index)
        End If
        
        If codigo <> "" Then
            TxtCodCuenta = RTrim(codigo)
            TxtDes_CtaContable = RTrim(descripcion)
        End If
    End With
    '''txtPorcentaje.SetFocus
    FunctButt1.SetFocus
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


Private Sub TxtDes_CtaContable_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Busca_Cuenta_Contable (2)
End Sub

Private Sub Reporte()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim strSQL As String
    
    strSQL = "FI_CONSULTA_SALDO_ENTREGAS_A_RENDIR '" & DtpFecha.Value & "','" & txtCod_TipAne & "','" & txtCod_Anexo & "','" & TxtCodCuenta & "'"
    
    

    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptCuentasArendir.XLT"
    oo.Visible = True
    oo.displayalerts = False
    
    oo.Run "reporte", sRutaLogo, oRs, TxtCodCuenta & " - " & TxtDes_CtaContable
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

