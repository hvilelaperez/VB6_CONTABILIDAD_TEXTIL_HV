VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmGenerarCtaCteHistorica_ajuste 
   Caption         =   "Saldos en Moneda Origen"
   ClientHeight    =   2880
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7725
   LinkTopic       =   "Form1"
   ScaleHeight     =   2880
   ScaleWidth      =   7725
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Argumentos de Búsqueda"
      Height          =   2760
      Left            =   45
      TabIndex        =   7
      Top             =   15
      Width           =   7560
      Begin VB.OptionButton optFormato2 
         Caption         =   "Formato 2"
         Height          =   315
         Left            =   3960
         TabIndex        =   12
         Top             =   1560
         Width           =   1095
      End
      Begin VB.OptionButton optFormato1 
         Caption         =   "Formato 1"
         Height          =   315
         Left            =   2670
         TabIndex        =   11
         Top             =   1560
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.TextBox txtPeriodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1920
         MaxLength       =   2
         TabIndex        =   1
         Top             =   270
         Width           =   360
      End
      Begin VB.TextBox txtCuenta 
         Height          =   285
         Left            =   1275
         TabIndex        =   4
         Top             =   1080
         Width           =   1290
      End
      Begin VB.TextBox txtDes_Cuenta 
         Height          =   285
         Left            =   2650
         TabIndex        =   5
         Top             =   1080
         Width           =   4335
      End
      Begin VB.TextBox txtCod_TipoOri 
         Height          =   300
         Left            =   1275
         TabIndex        =   2
         Top             =   675
         Width           =   375
      End
      Begin VB.TextBox txtDes_TipoOri 
         Height          =   300
         Left            =   1695
         TabIndex        =   3
         Top             =   675
         Width           =   1530
      End
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1290
         MaxLength       =   4
         TabIndex        =   0
         Top             =   270
         Width           =   540
      End
      Begin FunctionsButtons.FunctButt acbOkCancel 
         Height          =   525
         Left            =   2700
         TabIndex        =   6
         Top             =   2040
         Width           =   2325
         _ExtentX        =   4101
         _ExtentY        =   926
         Custom          =   $"frmGenerarCtaCteHistorica_ajuste.frx":0000
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1100
         ControlHeigth   =   500
         ControlSeparator=   80
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta"
         Height          =   195
         Left            =   150
         TabIndex        =   10
         Top             =   1125
         Width           =   510
      End
      Begin VB.Label Label21 
         Caption         =   "Tipo Origen"
         Height          =   450
         Left            =   150
         TabIndex        =   9
         Top             =   630
         Width           =   495
      End
      Begin VB.Label Label1 
         Caption         =   "Año :"
         Height          =   210
         Left            =   180
         TabIndex        =   8
         Tag             =   "Document Type"
         Top             =   300
         Width           =   870
      End
   End
End
Attribute VB_Name = "frmGenerarCtaCteHistorica_ajuste"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public codigo As String
Public descripcion As String
Public TipoAdd As String
Public sOpcion As String

Sub MUESTRA_TIPO_ORIGEN(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                strSQL = "SELECT DES_TIPOORI from CN_TIPO_ORIGEN where COD_TIPOORI = '" & txtCod_TipoOri.Text & "'"
                txtDes_TipoOri.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
               txtCuenta.SetFocus
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral
                Dim rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT COD_TIPOORI as Código, DES_TIPOORI as Descripción FROM CN_TIPO_ORIGEN WHERE COD_TIPOORI LIKE '" & Trim(txtDes_TipoOri.Text) & "%'"
                Else
                    oTipo.sQuery = "SELECT COD_TIPOORI as Código, DES_TIPOORI as Descripción FROM CN_TIPO_ORIGEN "
                End If
                
                oTipo.CARGAR_DATOS
                oTipo.Show 1
                If codigo <> "" Then
                    txtCod_TipoOri.Text = Trim(codigo)
                    txtDes_TipoOri.Text = Trim(descripcion)
                    txtCuenta.SetFocus
                End If
                codigo = "": descripcion = ""
                Set oTipo = Nothing
                Set rs = Nothing
    End Select
End Sub

Private Sub acbOkCancel_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            If optFormato1.Value = True Then
                Reporte
            ElseIf optFormato2.Value = True Then
                Reporte2
            End If
        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Sub Reporte2()
Dim strSQL As String
'On Error GoTo Errox
Dim sempresas As String
Dim sRutaLogo As String
Dim SRUC As String
Dim oo As Object
Dim Ruta As String
Dim sTit As String

Ruta = ""

strSQL = "SELECT Raz_Social from seg_empresas where Cod_Empresa = '" & vemp & "'"
sempresas = Trim(DevuelveCampo(strSQL, cSEGURIDAD))

strSQL = "SELECT NUM_RUC FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
SRUC = Trim(DevuelveCampo(strSQL, cCONNECT))

strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
sRutaLogo = DevuelveCampo(strSQL, cCONNECT)

If Trim(txtCod_TipoOri.Text) = "FI" Then

    sTit = "SALDOS DE PRESTAMOS POR PAGAR"

ElseIf Trim(txtCod_TipoOri.Text) = "CO" Then

    sTit = "SALDOS DE CUENTAS POR PAGAR"
    
ElseIf Trim(txtCod_TipoOri.Text) = "VN" Then

    sTit = "SALDOS DE CUENTAS POR COBRAR"

Else

    sTit = "SALDOS DE CUENTAS POR COBRAR"
    
End If

If MsgBox("Desea imprimir usando Microsoft Excel?", vbQuestion + vbYesNo, "Imprimir Saldos en Moneda Origen") = vbYes Then

    Ruta = vRuta & "\RptCtaCteDetallada_Formato2.XLT"
    
    Set oo = CreateObject("excel.application")
    oo.workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.run "reporte", Trim(txtAno.Text), Trim(txtPeriodo.Text), Trim(txtCod_TipoOri.Text), _
        Trim(txtCuenta.Text), Trim(txtDes_TipoOri.Text), sempresas, cCONNECT, sTit
End If

Set oo = Nothing

Exit Sub
'Errox:
  '  MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Sub Reporte()
Dim strSQL As String
'On Error GoTo Errox
Dim sempresas As String
Dim sRutaLogo As String
Dim SRUC As String
Dim oo As Object
Dim Ruta As String

Ruta = ""

strSQL = "SELECT Raz_Social from seg_empresas where Cod_Empresa = '" & vemp & "'"
sempresas = Trim(DevuelveCampo(strSQL, cSEGURIDAD))

strSQL = "SELECT NUM_RUC FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
SRUC = Trim(DevuelveCampo(strSQL, cCONNECT))

strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
sRutaLogo = DevuelveCampo(strSQL, cCONNECT)

If sOpcion = "1" Then
If MsgBox("Desea imprimir usando Microsoft Excel?", vbQuestion + vbYesNo, "Imprimir Saldos en Moneda Origen") = vbYes Then

    Ruta = vRuta & "\RptCtaCteDetallada.XLT"
    
    Set oo = CreateObject("excel.application")
    oo.workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.run "reporte", Trim(txtAno.Text), Trim(txtPeriodo.Text), Trim(txtCod_TipoOri.Text), _
        Trim(txtCuenta.Text), Trim(txtDes_TipoOri.Text), sempresas, cCONNECT
Else
    Ruta = vRuta & "\RptCtaCteDetallada.OTS"
    
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "Reporte"
    
    oo.run Trim(txtAno.Text), Trim(txtPeriodo.Text), Trim(txtCod_TipoOri.Text), _
        Trim(txtCuenta.Text), Trim(txtDes_TipoOri.Text), sempresas, cCONNECT
End If
ElseIf sOpcion = "2" Then
If MsgBox("Desea imprimir usando Microsoft Excel?", vbQuestion + vbYesNo, "Imprimir Saldos en Moneda Origen") = vbYes Then

    Ruta = vRuta & "\PRUEBA.XLT"

    Set oo = CreateObject("excel.application")
oo.workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False

    oo.run "reporte", Trim(txtAno.Text), Trim(txtPeriodo.Text), Trim(txtCod_TipoOri.Text), _
        Trim(txtCuenta.Text), Trim(txtDes_Cuenta.Text), Trim(txtDes_TipoOri.Text), sempresas, SRUC, cCONNECT, sRutaLogo
End If
End If

Set oo = Nothing

Exit Sub
'Errox:
  '  MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub



Private Sub Form_Load()
    txtAno = sAnoContableVigente
    txtPeriodo = sPeriodoContableVigente
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
     txtPeriodo.SetFocus
    End If
End Sub

Private Sub txtCod_TipoOri_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Trim(txtCod_TipoOri.Text) = "" Then
             Call MUESTRA_TIPO_ORIGEN(3)
        Else
            Call MUESTRA_TIPO_ORIGEN(1)
        End If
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

Private Sub txtCuenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn And txtCuenta <> "" Then
        If RTrim(txtCuenta.Text) = "" Then
            BUSCA_CUENTACONTABLE 3
        Else
            BUSCA_CUENTACONTABLE 1
        End If

    End If
    
End Sub



Private Sub BUSCA_CUENTACONTABLE(Tipo As Integer)
On Error GoTo errx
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
            codigo = .gexLista.Value(.gexLista.Columns("Código").Index)
            descripcion = .gexLista.Value(.gexLista.Columns("Descripción").Index)
        End If
            
        
        If .gexLista.RowCount > 0 And Not .bCancel Then
            txtCuenta = codigo
            txtDes_Cuenta = descripcion
            acbOkCancel.SetFocus
            codigo = "": descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    
errx:
    errores err.Number
End Sub

Private Sub txtPeriodo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtCod_TipoOri.SetFocus
    End If

End Sub


