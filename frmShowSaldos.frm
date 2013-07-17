VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmShowSaldos 
   Caption         =   "Consultar Saldos por Cuenta"
   ClientHeight    =   9300
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11565
   LinkTopic       =   "Form1"
   ScaleHeight     =   9300
   ScaleWidth      =   11565
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame1 
      Caption         =   "Argumentos de Búsqueda"
      Height          =   1005
      Left            =   45
      TabIndex        =   7
      Top             =   15
      Width           =   11430
      Begin VB.TextBox TxtNivel 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   8130
         TabIndex        =   13
         Text            =   "0"
         Top             =   555
         Width           =   465
      End
      Begin VB.TextBox txtCod_Moneda 
         Height          =   285
         Left            =   3375
         TabIndex        =   2
         Top             =   225
         Width           =   615
      End
      Begin VB.TextBox txtNom_Moneda 
         Height          =   285
         Left            =   4095
         TabIndex        =   3
         Top             =   225
         Width           =   1680
      End
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1305
         MaxLength       =   4
         TabIndex        =   0
         Top             =   240
         Width           =   540
      End
      Begin VB.TextBox txtPeriodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1920
         MaxLength       =   2
         TabIndex        =   1
         Top             =   240
         Width           =   360
      End
      Begin VB.TextBox txtDes_Cuenta 
         Height          =   285
         Left            =   2670
         TabIndex        =   5
         Top             =   585
         Width           =   4335
      End
      Begin VB.TextBox txtCuenta 
         Height          =   285
         Left            =   1290
         TabIndex        =   4
         Top             =   585
         Width           =   1290
      End
      Begin FunctionsButtons.FunctButt funcBuscar 
         Height          =   480
         Left            =   9660
         TabIndex        =   6
         Top             =   285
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
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Nivel"
         Height          =   195
         Left            =   7590
         TabIndex        =   14
         Top             =   645
         Width           =   360
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Moneda"
         Height          =   195
         Left            =   2670
         TabIndex        =   11
         Top             =   255
         Width           =   585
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
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta"
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   630
         Width           =   510
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   7260
      Left            =   30
      TabIndex        =   9
      Top             =   1080
      Width           =   11430
      _ExtentX        =   20161
      _ExtentY        =   12806
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmShowSaldos.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmShowSaldos.frx":0352
      Column(2)       =   "frmShowSaldos.frx":041A
      Column(3)       =   "frmShowSaldos.frx":04BE
      Column(4)       =   "frmShowSaldos.frx":0562
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowSaldos.frx":063E
      FormatStyle(2)  =   "frmShowSaldos.frx":0776
      FormatStyle(3)  =   "frmShowSaldos.frx":0826
      FormatStyle(4)  =   "frmShowSaldos.frx":08DA
      FormatStyle(5)  =   "frmShowSaldos.frx":09B2
      FormatStyle(6)  =   "frmShowSaldos.frx":0A6A
      FormatStyle(7)  =   "frmShowSaldos.frx":0B4A
      FormatStyle(8)  =   "frmShowSaldos.frx":1002
      ImageCount      =   1
      ImagePicture(1) =   "frmShowSaldos.frx":144E
      PrinterProperties=   "frmShowSaldos.frx":17A0
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   3750
      TabIndex        =   12
      Top             =   8475
      Width           =   4170
      _ExtentX        =   7355
      _ExtentY        =   1191
      Custom          =   $"frmShowSaldos.frx":1978
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   675
      Left            =   8880
      TabIndex        =   15
      Top             =   8475
      Width           =   1650
      _ExtentX        =   2910
      _ExtentY        =   1191
      Custom          =   "0~0~CERRAR~True~True~&Cerrar/Abrir~0~0~~~0~True~False~&Cerrar/Abrir~"
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1600
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   765
      Top             =   8610
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmShowSaldos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim strSQL As String

Private Sub Form_Load()
    txtAno = sAnoContableVigente
    txtPeriodo = sPeriodoContableVigente

    txtCod_Moneda.Text = "SOL"
    txtNom_Moneda.Text = "SOLES"
    FunctButt2.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
End Sub

Private Sub funcBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Buscar
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "SALDOSXSUBDIARIO"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmShowSaldosCuentaxTipoDiario
            frmShowSaldosCuentaxTipoDiario.txtCuenta = GridEX1.Value(GridEX1.Columns("Cod_CtaCont").Index)
            frmShowSaldosCuentaxTipoDiario.txtDes_Cuenta = GridEX1.Value(GridEX1.Columns("DES_CtaCont").Index)
            frmShowSaldosCuentaxTipoDiario.txtAno = txtAno.Text
            frmShowSaldosCuentaxTipoDiario.txtPeriodo = txtPeriodo.Text
            frmShowSaldosCuentaxTipoDiario.txtCod_Moneda = txtCod_Moneda.Text
            frmShowSaldosCuentaxTipoDiario.txtNom_Moneda = txtNom_Moneda.Text
            frmShowSaldosCuentaxTipoDiario.Buscar
            frmShowSaldosCuentaxTipoDiario.fraDatos.Enabled = False
            frmShowSaldosCuentaxTipoDiario.Show vbModal
            Set frmShowSaldosCuentaxTipoDiario = Nothing
        Case "VERMOVIM"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmShowLineasCuentaContable
            frmShowLineasCuentaContable.sAno = txtAno
            frmShowLineasCuentaContable.speriodo = txtPeriodo
            frmShowLineasCuentaContable.sCod_Ctacont = GridEX1.Value(GridEX1.Columns("Cod_CtaCont").Index)
            frmShowLineasCuentaContable.sDes_CtaCont = GridEX1.Value(GridEX1.Columns("Des_CtaCont").Index)
            frmShowLineasCuentaContable.vCod_Moneda = txtCod_Moneda.Text
            frmShowLineasCuentaContable.vDes_Moneda = txtNom_Moneda.Text
            frmShowLineasCuentaContable.WindowState = 0
            frmShowLineasCuentaContable.sOpcion = "2"
            frmShowLineasCuentaContable.Caption = frmShowLineasCuentaContable.Caption & " " & frmShowLineasCuentaContable.sCod_Ctacont
            frmShowLineasCuentaContable.Buscar
            frmShowLineasCuentaContable.Show vbModal
            Set frmShowLineasCuentaContable = Nothing
        
            'If GridEX1.RowCount = 0 Then Exit Sub
            'Load frmShowConsultaMovim
            'frmShowConsultaMovim.txtAno = txtAno
            'frmShowConsultaMovim.txtPeriodo = txtPeriodo
            'frmShowConsultaMovim.txtCuenta = GridEX1.Value(GridEX1.Columns("Cod_CtaCont").Index)
            'frmShowConsultaMovim.txtDes_Cuenta = GridEX1.Value(GridEX1.Columns("DES_CtaCont").Index)
            'frmShowConsultaMovim.fraDatos.Visible = False
            'frmShowConsultaMovim.WindowState = 0
            'frmShowConsultaMovim.sopcion = "2"
            'frmShowConsultaMovim.Buscar
            'frmShowConsultaMovim.fraMovim.Top = frmShowConsultaMovim.fraDatos.Top
            'frmShowConsultaMovim.FunctButt1.Top = frmShowConsultaMovim.fraDatos.Top
            'frmShowConsultaMovim.FunctButt1.ChangeProperty "ENABLED", 0, False
            'frmShowConsultaMovim.FunctButt1.ChangeProperty "ENABLED", 1, False
            'frmShowConsultaMovim.FunctButt1.ChangeProperty "ENABLED", 2, False
            'frmShowConsultaMovim.Show vbModal
            'Set frmShowConsultaMovim = Nothing
        Case "IMPRIMIR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Dim iResp As Integer
            iResp = MsgBox("Desea Imprimir en Microsoft Excel?", vbYesNo + vbQuestion, "Confirmación")
            If iResp = vbYes Then
                imprimirExcel
            Else
                ImprimirOO
            End If
            'Call Reporte
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "CERRAR"
            Cerrar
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

Private Sub TxtNivel_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    funcBuscar.SetFocus
Else
    Call SoloNumeros(TxtNivel, KeyAscii, False)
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
On Error GoTo ERRX
Dim strSQL  As String

    Select Case Tipo
    Case 1:
        strSQL = "SELECT COD_CTACONT as 'Código', DES_CTACONT as 'Descripción' " & _
                 "FROM CN_PLANCONTABLE  WHERE ANO = '" & txtAno & "' AND   COD_CTACONT like '" & Trim(txtCuenta.Text) & "%' ORDER BY COD_CTACONT"
                
    Case 2, 3:
            strSQL = "SELECT COD_CTACONT AS 'Código', " & _
            " DES_CTACONT as 'Descripción' " & _
            "FROM CN_PLANCONTABLE " & _
            "WHERE ANO = '" & txtAno & "' AND  DES_CTACONT LIKE '%" & Trim(Me.txtDes_Cuenta.Text) _
            & "%' AND DATALENGTH(RTRIM(COD_CTACONT )) = 8 ORDER BY 2"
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
    
ERRX:
    errores err.Number
End Sub

Public Sub Buscar()
On Error GoTo dprDepurar

Dim ssql As String

ssql = "CN_Consulta_Saldo_Mensual '$','$','$','$',$"
ssql = VBsprintf(ssql, txtAno.Text, txtPeriodo.Text, txtCod_Moneda.Text, txtCuenta.Text, Val(TxtNivel.Text))

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)

SeteaGrid1
GridEX1.ContinuousScroll = True

GridEX1.Columns("Flg_Status_Cierre").Caption = "Status Cierre"
GridEX1.Columns("Flg_Status_Cierre").Width = 200
GridEX1.FrozenColumns = 1

GridEX1.Columns("SEL").ColumnType = jgexCheckBox
GridEX1.Columns("SEL").Visible = True
GridEX1.Columns("SEL").EditType = jgexEditCheckBox
GridEX1.Columns("SEL").Width = 500


Exit Sub

dprDepurar:
errores err.Number
  
End Sub

Private Sub SeteaGrid1()

GridEX1.Columns("Des_CtaCont").Width = 2800
GridEX1.Columns("Saldo_Inicial").Width = 1500
GridEX1.Columns("Imp_Debe").Width = 1500
GridEX1.Columns("Imp_Haber").Width = 1500
GridEX1.Columns("Saldo_Final").Width = 1500

GridEX1.Columns("Cod_CtaCont").Caption = "Cuenta"
GridEX1.Columns("Des_CtaCont").Caption = "Nombre Cuenta"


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

Private Sub imprimirExcel()
Dim oo As Object
Dim Ruta As String
On Error GoTo errReporte
    
    strSQL = "CN_Consulta_Saldo_Mensual '$','$','$','$',$"
    strSQL = VBsprintf(strSQL, txtAno.Text, txtPeriodo.Text, txtCod_Moneda.Text, txtCuenta.Text, Val(TxtNivel.Text))
    
    Ruta = vRuta & "\RptBalanceComprobacion.XLT"
    Set oo = CreateObject("excel.application")
    oo.workbooks.Open Ruta
    oo.Visible = False
    oo.DisplayAlerts = False
    oo.run "Reporte", strSQL, cCONNECT, Trim(txtAno.Text) & "/" & Trim(txtPeriodo.Text), txtCod_Moneda.Text & "-" & Trim(txtNom_Moneda.Text)
    oo.Visible = True
    Set oo = Nothing
    
Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Voucher Finanzas"
End Sub

Private Sub ImprimirOO()
Dim oo As Object
Dim Ruta As String
On Error GoTo errReporte
    
    strSQL = "CN_Consulta_Saldo_Mensual '$','$','$','$',$"
    strSQL = VBsprintf(strSQL, txtAno.Text, txtPeriodo.Text, txtCod_Moneda.Text, txtCuenta.Text, Val(TxtNivel.Text))
    
    Ruta = vRuta & "\RptBalanceComprobacion.OTS"
    
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "Reporte"
    
    oo.run strSQL, cCONNECT, Trim(txtAno.Text) & "/" & Trim(txtPeriodo.Text), txtCod_Moneda.Text & "-" & Trim(txtNom_Moneda.Text)
    Set oo = Nothing
    
Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Voucher Finanzas"
End Sub

Private Sub Cerrar()
On Error GoTo ERRX
Dim ireg As Long
Dim ssql As String
Dim vresp As Variant
Dim irow As Long
        vresp = MsgBox("Esta seguro de realizar el proceso ?", vbQuestion + vbYesNo, "confirmación")
        If vresp = vbNo Then Exit Sub
        
        
        If GridEX1.RowCount > 0 Then
            irow = GridEX1.Row
            For ireg = 1 To GridEX1.RowCount
                GridEX1.Row = ireg
            
                If GridEX1.Value(GridEX1.Columns("Sel").Index) = -1 Then

                    ssql = "CN_MAN_Control_Cierre_Cuentas '$', '$', '$' , '$', '$'"
                    ssql = VBsprintf(ssql, txtAno, txtPeriodo, _
                    GridEX1.Value(GridEX1.Columns("Cod_ctacont").Index), _
                    vusu, _
                    ComputerName())

                    ExecuteSQL cCONNECT, ssql
                End If
             Next
            Buscar
            GridEX1.Row = irow
        End If
Exit Sub
ERRX:
    errores err.Number
    Buscar
End Sub

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)

If GridEX1.Columns("Sel").Index = ColIndex Then
    Cancel = False
Else
    Cancel = True
End If
End Sub
