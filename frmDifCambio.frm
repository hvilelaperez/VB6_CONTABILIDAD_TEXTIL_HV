VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmDifCambio 
   Caption         =   "Ajuste Por Diferencia de Cambio"
   ClientHeight    =   2640
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6330
   LinkTopic       =   "Form1"
   ScaleHeight     =   2640
   ScaleWidth      =   6330
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   2535
      Left            =   45
      TabIndex        =   5
      Top             =   15
      Width           =   6210
      Begin VB.TextBox txtDes_Cuenta 
         Height          =   285
         Left            =   2835
         TabIndex        =   10
         Top             =   1320
         Width           =   3225
      End
      Begin VB.TextBox txtCuenta 
         Height          =   285
         Left            =   1455
         TabIndex        =   9
         Top             =   1320
         Width           =   1290
      End
      Begin VB.TextBox txtCod_Moneda 
         Height          =   285
         Left            =   1140
         TabIndex        =   2
         Top             =   960
         Width           =   660
      End
      Begin VB.TextBox txtNom_Moneda 
         Height          =   285
         Left            =   1860
         TabIndex        =   3
         Top             =   960
         Width           =   1680
      End
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1140
         MaxLength       =   4
         TabIndex        =   0
         Top             =   315
         Width           =   810
      End
      Begin VB.TextBox txtPeriodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1140
         MaxLength       =   2
         TabIndex        =   1
         Top             =   630
         Width           =   660
      End
      Begin FunctionsButtons.FunctButt funcBuscar 
         Height          =   480
         Left            =   1020
         TabIndex        =   4
         Top             =   1830
         Width           =   4290
         _ExtentX        =   7567
         _ExtentY        =   847
         Custom          =   $"frmDifCambio.frx":0000
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1000
         ControlHeigth   =   450
         ControlSeparator=   80
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta (Opcional)"
         Height          =   195
         Left            =   120
         TabIndex        =   11
         Top             =   1365
         Width           =   1275
      End
      Begin VB.Label Label3 
         Caption         =   "Tipo :"
         Height          =   210
         Left            =   165
         TabIndex        =   8
         Tag             =   "Document Type"
         Top             =   1005
         Width           =   585
      End
      Begin VB.Label Label2 
         Caption         =   "Periodo :"
         Height          =   210
         Left            =   180
         TabIndex        =   7
         Tag             =   "Document Type"
         Top             =   675
         Width           =   690
      End
      Begin VB.Label Label1 
         Caption         =   "Año :"
         Height          =   210
         Left            =   180
         TabIndex        =   6
         Tag             =   "Document Type"
         Top             =   330
         Width           =   585
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   1935
      Top             =   2415
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmDifCambio"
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

    txtCod_Moneda.Text = "CO"
    txtNom_Moneda.Text = "COMPRAS"
End Sub



Private Sub funcBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Load frmDetalleDifCambio
            frmDetalleDifCambio.txtAno = txtAno.Text
            frmDetalleDifCambio.txtPeriodo = txtPeriodo.Text
            frmDetalleDifCambio.sTipo = txtCod_Moneda.Text
            frmDetalleDifCambio.stipo1 = txtNom_Moneda.Text
            frmDetalleDifCambio.CtaContable = txtCuenta.Text
            frmDetalleDifCambio.Buscar
            frmDetalleDifCambio.Show vbModal
            Set frmShowSaldosCuentaxTipoDiario = Nothing
            
       Case "IMPRIMIR"
            Load frmRptDifCambio
            frmRptDifCambio.sANO = txtAno.Text
            frmRptDifCambio.speriodo = txtPeriodo.Text
            frmRptDifCambio.sTipo = txtCod_Moneda.Text
            frmRptDifCambio.stipo1 = txtNom_Moneda.Text
            frmRptDifCambio.scambio1 = DevuelveCampo("select tipo_cambio_dolar from CN_Tipo_Cambio_Ajuste where ano='" & txtAno.Text & "' And periodo ='" & txtPeriodo.Text & "'", cCONNECT)
            frmRptDifCambio.scambio2 = DevuelveCampo("select tipo_cambio_euros from CN_Tipo_Cambio_Ajuste where ano='" & txtAno.Text & "' And periodo ='" & txtPeriodo.Text & "'", cCONNECT)
            frmRptDifCambio.scambio3 = DevuelveCampo("select tipo_cambio_marcos from CN_Tipo_Cambio_Ajuste where ano='" & txtAno.Text & "' And periodo ='" & txtPeriodo.Text & "'", cCONNECT)
            frmRptDifCambio.scambio4 = DevuelveCampo("select tipo_cambio_francos from CN_Tipo_Cambio_Ajuste where ano='" & txtAno.Text & "'And periodo = '" & txtPeriodo.Text & "'", cCONNECT)
            frmRptDifCambio.sCuenta = txtCuenta.Text
            frmRptDifCambio.sACCION = "I"
            Set frmRptDifCambio.oParent = Me
            frmRptDifCambio.Show vbModal
            Set frmRptDifCambio = Nothing
        
        Case "SALDOS"
            Load FrmControlSaldos
            FrmControlSaldos.Show vbModal
            Set FrmControlSaldos = Nothing
            
        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Private Sub TxtAno_GotFocus()
SelectionText txtAno
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub


Private Sub txtCuenta_GotFocus()
    SelectionText txtCuenta
End Sub

Private Sub txtCuenta_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 40 Then
        txtDes_Cuenta.SetFocus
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
        .Cargar_Datos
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
                strSQL = "SELECT DES_TIPOORI from CN_TIPO_ORIGEN where COD_TIPOORI = '" & txtCod_Moneda.Text & "'"
                txtNom_Moneda.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                funcBuscar.SetFocus
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT COD_TIPOORI as Código, DES_TIPOORI as Descripción FROM CN_TIPO_ORIGEN  WHERE DES_TIPOORI LIKE '" & Trim(txtNom_Moneda.Text) & "%'"
                Else
                    oTipo.sQuery = "SELECT COD_TIPOORI as Código, DES_TIPOORI as Descripción FROM CN_TIPO_ORIGEN "
                End If
                
                oTipo.Cargar_Datos
                oTipo.Show 1
                If Codigo <> "" Then
                    txtCod_Moneda.Text = Trim(Codigo)
                    txtNom_Moneda.Text = Trim(Descripcion)
                    funcBuscar.SetFocus
                End If
                Codigo = "": Descripcion = ""
                Set oTipo = Nothing
                Set Rs = Nothing
    End Select
End Sub
