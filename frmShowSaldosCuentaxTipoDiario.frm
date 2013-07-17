VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmShowSaldosCuentaxTipoDiario 
   Caption         =   "Saldos de Cuenta por Tipo de Diario"
   ClientHeight    =   6675
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10755
   LinkTopic       =   "Form1"
   ScaleHeight     =   6675
   ScaleWidth      =   10755
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraDatos 
      Caption         =   "Argumentos de Búsqueda"
      Height          =   1020
      Left            =   15
      TabIndex        =   0
      Top             =   0
      Width           =   10680
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1455
         MaxLength       =   4
         TabIndex        =   6
         Top             =   240
         Width           =   540
      End
      Begin VB.TextBox txtPeriodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2085
         MaxLength       =   2
         TabIndex        =   5
         Top             =   240
         Width           =   360
      End
      Begin VB.TextBox txtNom_Moneda 
         Height          =   285
         Left            =   4260
         TabIndex        =   4
         Top             =   225
         Width           =   1680
      End
      Begin VB.TextBox txtCod_Moneda 
         Height          =   285
         Left            =   3540
         TabIndex        =   3
         Top             =   225
         Width           =   615
      End
      Begin VB.TextBox txtDes_Cuenta 
         Height          =   285
         Left            =   2835
         TabIndex        =   2
         Top             =   600
         Width           =   5145
      End
      Begin VB.TextBox txtCuenta 
         Height          =   285
         Left            =   1455
         TabIndex        =   1
         Top             =   600
         Width           =   1290
      End
      Begin FunctionsButtons.FunctButt funcBuscar 
         Height          =   480
         Left            =   8760
         TabIndex        =   7
         Top             =   345
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   847
         Custom          =   "0~0~BUSCAR~True~True~&Buscar~0~0~4~~0~True~False~&Buscar~"
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1000
         ControlHeigth   =   450
         ControlSeparator=   80
      End
      Begin VB.Label Label1 
         Caption         =   "Año / Período:"
         Height          =   210
         Left            =   120
         TabIndex        =   10
         Tag             =   "Document Type"
         Top             =   270
         Width           =   1230
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Moneda "
         Height          =   195
         Left            =   2835
         TabIndex        =   9
         Top             =   255
         Width           =   630
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta "
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   645
         Width           =   555
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4620
      Left            =   0
      TabIndex        =   11
      Top             =   1110
      Width           =   10695
      _ExtentX        =   18865
      _ExtentY        =   8149
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmShowSaldosCuentaxTipoDiario.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmShowSaldosCuentaxTipoDiario.frx":0352
      Column(2)       =   "frmShowSaldosCuentaxTipoDiario.frx":041A
      Column(3)       =   "frmShowSaldosCuentaxTipoDiario.frx":04BE
      Column(4)       =   "frmShowSaldosCuentaxTipoDiario.frx":0562
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowSaldosCuentaxTipoDiario.frx":063E
      FormatStyle(2)  =   "frmShowSaldosCuentaxTipoDiario.frx":0776
      FormatStyle(3)  =   "frmShowSaldosCuentaxTipoDiario.frx":0826
      FormatStyle(4)  =   "frmShowSaldosCuentaxTipoDiario.frx":08DA
      FormatStyle(5)  =   "frmShowSaldosCuentaxTipoDiario.frx":09B2
      FormatStyle(6)  =   "frmShowSaldosCuentaxTipoDiario.frx":0A6A
      FormatStyle(7)  =   "frmShowSaldosCuentaxTipoDiario.frx":0B4A
      FormatStyle(8)  =   "frmShowSaldosCuentaxTipoDiario.frx":1002
      ImageCount      =   1
      ImagePicture(1) =   "frmShowSaldosCuentaxTipoDiario.frx":144E
      PrinterProperties=   "frmShowSaldosCuentaxTipoDiario.frx":17A0
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   3817
      TabIndex        =   12
      Top             =   5850
      Width           =   3120
      _ExtentX        =   5503
      _ExtentY        =   1191
      Custom          =   $"frmShowSaldosCuentaxTipoDiario.frx":1978
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
End
Attribute VB_Name = "frmShowSaldosCuentaxTipoDiario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String

Private Sub Form_Load()
    txtAno = sAnoContableVigente
    txtPeriodo = sPeriodoContableVigente
    
    txtCod_Moneda.Text = "SOL"

Dim oFrm As New Frm_Toolbar
oFrm.CambiarContenedor Me
Set oFrm = Nothing
    
    
End Sub

Private Sub funcBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Buscar
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "VERMOVIM"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmShowLineasCuentaContable
            frmShowLineasCuentaContable.sAno = txtAno
            frmShowLineasCuentaContable.sCod_TipoDiario = GridEX1.Value(GridEX1.Columns("cod_tipodiario").Index)
            frmShowLineasCuentaContable.sDes_Tipodiario = GridEX1.Value(GridEX1.Columns("DES_tipodiario").Index)
            frmShowLineasCuentaContable.speriodo = txtPeriodo
            frmShowLineasCuentaContable.sCod_Ctacont = GridEX1.Value(GridEX1.Columns("Cod_CtaCont").Index)
            frmShowLineasCuentaContable.sDes_CtaCont = GridEX1.Value(GridEX1.Columns("DES_CtaCont").Index)
            frmShowLineasCuentaContable.WindowState = 0
            frmShowLineasCuentaContable.sopcion = "4"
            frmShowLineasCuentaContable.Caption = frmShowLineasCuentaContable.Caption & " " & frmShowLineasCuentaContable.sCod_Ctacont
            frmShowLineasCuentaContable.Buscar
            frmShowLineasCuentaContable.Show vbModal
            Set frmShowLineasCuentaContable = Nothing
            
'            Load frmShowConsultaMovim
'            frmShowConsultaMovim.txtAno = txtAno
'            frmShowConsultaMovim.txtPeriodo = txtPeriodo
'            frmShowConsultaMovim.txtCuenta = GridEX1.Value(GridEX1.Columns("Cod_CtaCont").Index)
'            frmShowConsultaMovim.txtDes_Cuenta = GridEX1.Value(GridEX1.Columns("DES_CtaCont").Index)
'            frmShowConsultaMovim.fraDatos.Visible = False
'            frmShowConsultaMovim.WindowState = 0
'            frmShowConsultaMovim.sOpcion = "1"
'            frmShowConsultaMovim.Buscar
'            frmShowConsultaMovim.fraMovim.Top = frmShowConsultaMovim.fraDatos.Top
'            frmShowConsultaMovim.FunctButt1.Top = frmShowConsultaMovim.fraDatos.Top
'            frmShowConsultaMovim.FunctButt1.ChangeProperty "ENABLED", 0, False
'            frmShowConsultaMovim.FunctButt1.ChangeProperty "ENABLED", 1, False
'            frmShowConsultaMovim.FunctButt1.ChangeProperty "ENABLED", 2, False
'            frmShowConsultaMovim.Show vbModal
'            Set frmShowConsultaMovim = Nothing
        
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub TxtAno_GotFocus()
SelectionText txtAno
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub txtDes_Cuenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        BUSCA_CUENTACONTABLE 2
    End If

End Sub

Private Sub txtPeriodo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtCod_Moneda.SetFocus
    End If
End Sub

Private Sub TxtPeriodo_Gotfocus()
    SelectionText txtPeriodo
End Sub

Private Sub TxtCod_Moneda_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Trim(txtCod_Moneda.Text) = "" Then
             Call MUESTRA_MONEDAS(3)
        Else
            Call MUESTRA_MONEDAS(1)
        End If
    End If
End Sub

Sub MUESTRA_MONEDAS(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                strSQL = "SELECT NOM_MONEDA from TG_MONEDA where COD_MONEDA = '" & txtCod_Moneda.Text & "'"
                txtNom_Moneda.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                txtCuenta.SetFocus
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA  WHERE NOM_MONEDA LIKE '" & Trim(txtNom_Moneda.Text) & "%'"
                Else
                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA "
                End If
                
                oTipo.CARGAR_DATOS
                oTipo.Show 1
                If Codigo <> "" Then
                    txtCod_Moneda.Text = Trim(Codigo)
                    txtNom_Moneda.Text = Trim(Descripcion)
                    txtCuenta.SetFocus
                End If
                Codigo = "": Descripcion = ""
                Set oTipo = Nothing
                Set Rs = Nothing
    End Select
End Sub


Private Sub txtCuenta_GotFocus()
    SelectionText txtCuenta
End Sub

Private Sub txtCuenta_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 40 Then
      txtDes_Cuenta.SetFocus
End If
End Sub

Private Sub txtCuenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn And txtCuenta <> "" Then
        If RTrim(txtCuenta.Text) = "" Then
            BUSCA_CUENTACONTABLE 3
        Else
            BUSCA_CUENTACONTABLE 1
        End If
    Else
        If KeyAscii = vbKeyReturn Then
            funcBuscar.SetFocus
        End If
    End If
    
End Sub


Private Sub BUSCA_CUENTACONTABLE(Tipo As Integer)
On Error GoTo errx
Dim strSQL  As String

    Select Case Tipo
    Case 1:
        strSQL = "SELECT COD_CTACONT as 'Código', DES_CTACONT as 'Descripción' " & _
                 "FROM CN_PLANCONTABLE WHERE ANO = '" & txtAno & "' AND  COD_CTACONT like '" & Trim(txtCuenta.Text) & "%' ORDER BY COD_CTACONT "
                
    Case 2, 3:
            strSQL = "SELECT COD_CTACONT AS 'Código', " & _
            " DES_CTACONT as 'Descripción' " & _
            "FROM CN_PLANCONTABLE " & _
            "WHERE ANO = '" & txtAno & "' AND  DES_CTACONT LIKE '%" & Trim(Me.txtDes_Cuenta.Text) _
            & "%' AND DATALENGTH(RTRIM(COD_CTACONT)) = 8 ORDER BY 2"
    End Select
    
    With frmBusqGeneral3
        .Caption = "Buscar Cuenta"
        .sQuery = strSQL
        .CARGAR_DATOS
        Set .oParent = Me
        
        .gexLista.Columns("Código").Caption = "Código"
        .gexLista.Columns("Descripción").Caption = "Desc. Cuenta"
        
        .gexLista.Columns("Descripción").Width = 4800
                
        If .gexLista.RowCount > 1 Then
            .Show vbModal
        Else
            Codigo = .gexLista.Value(.gexLista.Columns("Código").Index)
            Descripcion = .gexLista.Value(.gexLista.Columns("Descripción").Index)
        End If
            
        
        If .gexLista.RowCount > 0 And Not .bCancel Then
            txtCuenta = Codigo
            txtDes_Cuenta = Descripcion
            funcBuscar.SetFocus
            Codigo = "": Descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    
errx:
    errores err.Number
End Sub

Public Sub Buscar()
On Error GoTo dprDepurar

Dim sSQL As String

sSQL = "CN_Consulta_Saldo_MensualxTipoDiario '$','$','$','$','$'"
sSQL = VBsprintf(sSQL, txtAno.Text, txtPeriodo.Text, txtCod_Moneda.Text, "", txtCuenta.Text)

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

SeteaGrid1
GridEX1.ContinuousScroll = True

Exit Sub

dprDepurar:
errores err.Number
  
End Sub

Private Sub SeteaGrid1()

GridEX1.Columns("Cod_tipoDiario").Width = 800
GridEX1.Columns("Des_tipoDiario").Width = 2800

GridEX1.Columns("Cod_CtaCont").Visible = False
GridEX1.Columns("Des_CtaCont").Visible = False

GridEX1.Columns("Saldo_Inicial").Width = 1500
GridEX1.Columns("Imp_Debe").Width = 1500
GridEX1.Columns("Imp_Haber").Width = 1500
GridEX1.Columns("Saldo_Final").Width = 1500

GridEX1.Columns("Cod_CtaCont").Caption = "Cuenta"
GridEX1.Columns("Des_CtaCont").Caption = "Nombre Cuenta"

GridEX1.Columns("Cod_tipoDiario").Caption = "SubDiario"
GridEX1.Columns("Des_tipoDiario").Caption = "Nombre SubDiario"

GridEX1.Columns("Saldo_inicial").Caption = "Saldo Inicio Mes"
GridEX1.Columns("Imp_debe").Caption = "Movim Debe Mes"
GridEX1.Columns("Imp_haber").Caption = "Movim Haber Mes"
GridEX1.Columns("Saldo_final").Caption = "Saldo Final Mes"

GridEX1.Columns("Saldo_inicial").Format = "#,###,###.00"
GridEX1.Columns("Imp_debe").Format = "#,###,###.00"
GridEX1.Columns("Imp_haber").Format = "#,###,###.00"
GridEX1.Columns("Saldo_final").Format = "#,###,###.00"

End Sub

Private Sub GridEX1_DblClick()
    Dim i As Integer
    For i = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(i).Key & Chr(34) & ").width = " & CStr(GridEX1.Columns(i).Width)
    Next
    
    For i = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(i).Key & Chr(34) & ").CAPTION = " & Chr(34) & CStr(GridEX1.Columns(i).Key) & Chr(34)
    Next
End Sub





