VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form FrmComparativoCuenta 
   Caption         =   "Comparativo Contable Administrativo"
   ClientHeight    =   3615
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7770
   LinkTopic       =   "Form1"
   ScaleHeight     =   3615
   ScaleWidth      =   7770
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   3375
      Left            =   120
      TabIndex        =   9
      Top             =   120
      Width           =   7455
      Begin VB.OptionButton optDiferencias 
         Caption         =   "Sólo Diferencias"
         Height          =   375
         Left            =   2640
         TabIndex        =   21
         Top             =   2280
         Value           =   -1  'True
         Width           =   1575
      End
      Begin VB.OptionButton optTotal 
         Caption         =   "Total"
         Height          =   375
         Left            =   240
         TabIndex        =   20
         Top             =   2280
         Width           =   1575
      End
      Begin VB.TextBox txtFrancos 
         Height          =   285
         Left            =   6360
         TabIndex        =   7
         Top             =   1890
         Width           =   735
      End
      Begin VB.TextBox txtEuros 
         Height          =   285
         Left            =   3840
         TabIndex        =   6
         Top             =   1890
         Width           =   735
      End
      Begin VB.TextBox txtDolares 
         Height          =   285
         Left            =   1560
         TabIndex        =   5
         Top             =   1890
         Width           =   735
      End
      Begin VB.TextBox txtDes_Origen 
         Height          =   285
         Left            =   1920
         TabIndex        =   15
         Top             =   1080
         Width           =   1575
      End
      Begin VB.TextBox txtCod_Origen 
         Height          =   285
         Left            =   1425
         MaxLength       =   1
         TabIndex        =   3
         Text            =   "N"
         Top             =   1080
         Width           =   375
      End
      Begin VB.TextBox txtCod_TipoOri 
         Height          =   300
         Left            =   1425
         TabIndex        =   2
         Top             =   645
         Width           =   375
      End
      Begin VB.TextBox txtDes_TipoOri 
         Height          =   300
         Left            =   1920
         TabIndex        =   13
         Top             =   645
         Width           =   2235
      End
      Begin VB.TextBox txtCuenta 
         Height          =   285
         Left            =   1425
         TabIndex        =   4
         Top             =   1440
         Width           =   1290
      End
      Begin VB.TextBox txtDes_Cuenta 
         Height          =   285
         Left            =   2760
         TabIndex        =   11
         Top             =   1440
         Width           =   4335
      End
      Begin VB.TextBox txtPeriodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2040
         MaxLength       =   2
         TabIndex        =   1
         Top             =   240
         Width           =   360
      End
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1425
         MaxLength       =   4
         TabIndex        =   0
         Top             =   240
         Width           =   540
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   2400
         TabIndex        =   8
         Top             =   2760
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"FrmComparativoCuenta.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Cambio Francos:"
         Height          =   195
         Left            =   5040
         TabIndex        =   19
         Top             =   1920
         Width           =   1185
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Cambio Euros:"
         Height          =   195
         Left            =   2640
         TabIndex        =   18
         Top             =   1920
         Width           =   1020
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Cambio Dolares:"
         Height          =   195
         Left            =   240
         TabIndex        =   17
         Top             =   1920
         Width           =   1155
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "Origen :"
         Height          =   195
         Left            =   240
         TabIndex        =   16
         Top             =   1080
         Width           =   555
      End
      Begin VB.Label Label21 
         Caption         =   "Tipo Origen"
         Height          =   450
         Left            =   240
         TabIndex        =   14
         Top             =   720
         Width           =   855
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta"
         Height          =   195
         Left            =   240
         TabIndex        =   12
         Top             =   1485
         Width           =   510
      End
      Begin VB.Label Label1 
         Caption         =   "Año / Período:"
         Height          =   210
         Left            =   240
         TabIndex        =   10
         Tag             =   "Document Type"
         Top             =   270
         Width           =   1230
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   9360
      Top             =   3600
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmComparativoCuenta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public codigo As String
Public descripcion As String
Public TipoAdd As String
Dim strSQL As String

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 Select Case ActionName
        Case "IMPR"
        
        If txtAno.Text = "" Then
            MsgBox "Ingrese el Año", vbExclamation, "Mensaje"
            Exit Sub
        End If
        
        If txtPeriodo.Text = "" Then
            MsgBox "Ingrese el Mes", vbExclamation, "Mensaje"
            Exit Sub
        End If
        
        If txtCod_TipoOri.Text = "" Then
            MsgBox "Ingrese el tipo", vbExclamation, "Mensaje"
            Exit Sub
        End If
        
        If txtCuenta.Text = "" Then
            MsgBox "Ingrese la Cuenta", vbExclamation, "Mensaje"
            Exit Sub
        End If
                
        
            Reporte
        Case "SALIR"
            Unload Me
    End Select
End Sub


Sub Reporte()
On Error GoTo errReporte
Dim oo As Object
Dim sRuta_Logo As String
 
Set oo = CreateObject("excel.application")
oo.Workbooks.Open vRuta & "\rptComparativoContabilidadvsAdministracion.XLT"
oo.Visible = True
oo.DisplayAlerts = False

Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)


strSQL = "CN_COMPARA_CTACTE_CONTABLE_ADIMINSTRATIVA '" & Trim(txtAno.Text) & "','" & Trim(txtPeriodo.Text) & "','" & Trim(txtCod_TipoOri.Text) & "','" & Trim(txtCuenta.Text) & "','" & Trim(txtCod_Origen.Text) & "'," & CDbl(txtDolares.Text) & "," & CDbl(txteuros.Text) & "," & CDbl(txtfrancos.Text) & ",'" & IIf(optDiferencias.Value = True, "S", "N") & "'"
oo.Visible = True
oo.DisplayAlerts = False
oo.Run "reporte", strSQL, cCONNECT, rutaLogo, Trim(txtAno.Text), Trim(txtPeriodo.Text), CDbl(txtDolares.Text), CDbl(txteuros.Text), CDbl(txtfrancos.Text)

Set oo = Nothing

Exit Sub
errReporte:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub


Private Sub TxtAno_GotFocus()
SelectionText txtAno
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
  txtPeriodo.SetFocus
  End If
End Sub

Private Sub txtCod_Origen_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.txtCod_Origen.Text) = "" Then
            Call Me.BUSCA_ORIGEN_T(3)
        Else
            Call Me.BUSCA_ORIGEN_T(1)
        End If
        txtCuenta.SetFocus
    End If
End Sub

Private Sub txtCod_TipoOri_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Trim(txtCod_TipoOri.Text) = "" Then
             Call MUESTRA_TIPO_ORIGEN(3)
             
        Else
            Call MUESTRA_TIPO_ORIGEN(1)
        End If
        If txtCod_TipoOri = "CO" Then
            txtDolares.Text = DevuelveCampo(" SELECT Tipo_Cambio_Dolar FROM  CN_Tipo_Cambio_Ajuste WHERE  ano='" & Trim(txtAno.Text) & "' AND Periodo='" & Trim(txtPeriodo) & "' ", cCONNECT)
            txteuros.Text = DevuelveCampo(" SELECT Tipo_Cambio_Euros FROM  CN_Tipo_Cambio_Ajuste WHERE  ano='" & Trim(txtAno.Text) & "' AND Periodo='" & Trim(txtPeriodo) & "' ", cCONNECT)
            txtfrancos.Text = DevuelveCampo(" SELECT Tipo_Cambio_Francos FROM  CN_Tipo_Cambio_Ajuste WHERE  ano='" & Trim(txtAno.Text) & "' AND Periodo='" & Trim(txtPeriodo) & "' ", cCONNECT)
        Else
            txtDolares.Text = DevuelveCampo(" SELECT Tipo_Cambio_Dolar_Compra FROM  CN_Tipo_Cambio_Ajuste WHERE  ano='" & Trim(txtAno.Text) & "' AND Periodo='" & Trim(txtPeriodo) & "' ", cCONNECT)
            txteuros.Text = DevuelveCampo(" SELECT Tipo_Cambio_Euros_Compra FROM  CN_Tipo_Cambio_Ajuste WHERE  ano='" & Trim(txtAno.Text) & "' AND Periodo='" & Trim(txtPeriodo) & "' ", cCONNECT)
            txtfrancos.Text = DevuelveCampo(" SELECT Tipo_Cambio_Francos_Compra FROM  CN_Tipo_Cambio_Ajuste WHERE  ano='" & Trim(txtAno.Text) & "' AND Periodo='" & Trim(txtPeriodo) & "' ", cCONNECT)
        End If
        txtCod_Origen.SetFocus
    End If
End Sub


Public Sub BUSCA_ORIGEN_T(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Des_Origen as 'Descripción' FROM  cn_origen WHERE Origen = '" & Trim(Me.txtCod_Origen.Text) & "'"
                    Me.txtDes_Origen.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Origen as 'Código', Des_Origen as 'Descripción' FROM cn_origen WHERE Des_Origen LIKE '%" & Trim(Me.txtCod_Origen) & "%' ORDER BY Des_Origen"
                    Else
                        oTipo.sQuery = "SELECT ORIGEN as 'Código', Des_Origen AS 'Descripción' FROM Cn_Origen ORDER BY Des_Origen"
                    End If
                    
                    
                    oTipo.CARGAR_DATOS
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.txtCod_Origen = Trim(codigo)
                        Me.txtDes_Origen = Trim(descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
    codigo = ""
    descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA ORIGEN"
End Sub


Sub MUESTRA_TIPO_ORIGEN(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                strSQL = "SELECT DES_TIPOORI from CN_TIPO_ORIGEN where COD_TIPOORI = '" & txtCod_TipoOri.Text & "'"
                txtDes_TipoOri.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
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

                End If
                codigo = "": descripcion = ""
                Set oTipo = Nothing
                Set rs = Nothing
    End Select
End Sub


Private Sub txtCuenta_GotFocus()
    SelectionText txtCuenta
End Sub

Private Sub txtCuenta_KeyPress(KeyAscii As Integer)
   If KeyAscii = vbKeyReturn And txtAno.Text <> "" Then
            If RTrim(txtCuenta.Text) = "" Then
                BUSCA_CUENTACONTABLE 3, txtCuenta, txtDes_Cuenta
                txtDolares.SetFocus
            Else
                BUSCA_CUENTACONTABLE 1, txtCuenta, txtDes_Cuenta
                txtDolares.SetFocus
            End If
    End If
    
End Sub

Private Sub BUSCA_CUENTACONTABLE(Tipo As Integer, cod As TextBox, des As TextBox)
On Error GoTo errx
Dim strSQL  As String

    Select Case Tipo
    Case 1:
        strSQL = "SELECT Cod_CtaCont as 'Código', Des_CtaCont as 'Descripción' " & _
                 "FROM CN_PlanContable WHERE ano='" & txtAno.Text & "' and  Cod_CtaCont like '" & cod.Text & "%' ORDER BY Cod_CtaCont "
                
    Case 2, 3:
            strSQL = "SELECT Cod_CtaCont AS 'Código', " & _
            " Des_CtaCont as 'Descripción' " & _
            "FROM CN_PlanContable " & _
            "WHERE ano='" & txtAno.Text & "' and  Des_CtaCont LIKE '%" & Trim(des.Text) _
            & "%' ORDER BY 2"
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
            cod = codigo
            des = descripcion

      
            codigo = "": descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    'Unload frmBusqGeneral3
errx:
      err.Raise err.Number, err.Source, err.Description
  MsgBox err.Description
End Sub



Private Sub txtDes_Cuenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
         BUSCA_CUENTACONTABLE 3, txtCuenta, txtDes_Cuenta
    End If
End Sub



Private Sub txtDolares_GotFocus()
SelectionText txtDolares
End Sub


Private Sub txtDolares_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txteuros.SetFocus
End If
SoloNumeros txtDolares, KeyAscii, True, 3

End Sub

Private Sub txtEuros_GotFocus()
SelectionText txteuros
End Sub


Private Sub txtEuros_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtfrancos.SetFocus
End If
SoloNumeros txteuros, KeyAscii, True, 3
End Sub

Private Sub txtFrancos_GotFocus()
SelectionText txtfrancos
End Sub

Private Sub txtFrancos_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
FunctButt3.SetFocus
End If
SoloNumeros txtfrancos, KeyAscii, True, 3
End Sub



Private Sub TxtPeriodo_Gotfocus()
    SelectionText txtPeriodo
End Sub

Private Sub txtPeriodo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
  txtCod_TipoOri.SetFocus
  
  
  End If
End Sub
