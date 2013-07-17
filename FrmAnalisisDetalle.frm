VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmAnalisisDetalle 
   Caption         =   "Analisis Detallado Por Cuenta"
   ClientHeight    =   2655
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7635
   LinkTopic       =   "Form1"
   ScaleHeight     =   2655
   ScaleWidth      =   7635
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   240
      TabIndex        =   4
      Top             =   360
      Width           =   7095
      Begin VB.TextBox txtCuentaDes 
         Height          =   285
         Left            =   2850
         TabIndex        =   6
         Top             =   840
         Width           =   3750
      End
      Begin VB.TextBox txtCuenta 
         Height          =   285
         Left            =   1560
         TabIndex        =   2
         Top             =   840
         Width           =   1290
      End
      Begin VB.TextBox txtPeriodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2265
         MaxLength       =   2
         TabIndex        =   1
         Top             =   360
         Width           =   360
      End
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1560
         MaxLength       =   4
         TabIndex        =   0
         Top             =   360
         Width           =   660
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta :"
         Height          =   195
         Left            =   360
         TabIndex        =   7
         Top             =   885
         Width           =   600
      End
      Begin VB.Label Label1 
         Caption         =   "Año/Periodo :"
         Height          =   210
         Left            =   360
         TabIndex        =   5
         Tag             =   "Document Type"
         Top             =   360
         Width           =   1455
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2520
      TabIndex        =   3
      Top             =   1920
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmAnalisisDetalle.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   6720
      Top             =   2160
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmAnalisisDetalle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public codigo As String
Public descripcion As String
Public TipoAdd As String


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
   Select Case ActionName
        Case "IMPRIMIR"
            
        If txtAno.Text = "" Then
         MsgBox "Ingrese El Año", vbExclamation, "Mensaje"
         txtAno.SetFocus
         Exit Sub
        End If
            
        If txtPeriodo.Text = "" Then
         MsgBox "Ingrese El Periodo", vbExclamation, "Mensaje"
         txtPeriodo.SetFocus
         Exit Sub
        End If
        
        If txtCuenta.Text = "" Then
         MsgBox "Ingrese La Cuenta", vbExclamation, "Mensaje"
         txtCuenta.SetFocus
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
Dim strSql As String
 
Set oo = CreateObject("excel.application")
oo.Workbooks.Open vRuta & "\RptAnalisiCuentaDetallada.XLT"
oo.Visible = True
oo.DisplayAlerts = False

Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)


strSql = "CN_ANALISIS_DETALLE_CTACONT_DESTINO '" & Trim(txtAno.Text) & "','" & Trim(txtPeriodo.Text) & "','" & Trim(txtCuenta.Text) & "'"
oo.Visible = True
oo.DisplayAlerts = False
oo.Run "reporte", strSql, cCONNECT, rutaLogo

Set oo = Nothing

Exit Sub
errReporte:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub


Private Sub txtAno_GotFocus()
SelectionText txtAno
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtPeriodo.SetFocus
End If
SoloNumeros txtAno, KeyAscii, False
End Sub

Private Sub txtCuenta_GotFocus()
SelectionText txtCuenta
End Sub

Private Sub txtCuenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And txtAno.Text = "" Then
        MsgBox "Ingrese El Año ", vbExclamation, "Mensaje"
    Exit Sub
    End If

    If KeyAscii = vbKeyReturn And txtCuenta <> "" Then
        If RTrim(txtCuenta.Text) = "" Then
            BUSCA_CUENTACONTABLE_0 3
        Else
            BUSCA_CUENTACONTABLE_0 1
        End If
       
    End If
     If KeyAscii = 13 Then
            FunctButt1.SetFocus
        End If
    
End Sub


Private Sub txtCuentaDes_GotFocus()
SelectionText txtCuentaDes
End Sub

Private Sub txtCuentaDes_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        BUSCA_CUENTACONTABLE_0 3
    End If
End Sub


Private Sub BUSCA_CUENTACONTABLE_0(tipo As Integer)
On Error GoTo errx
Dim strSql  As String

    Select Case tipo
    Case 1:
        strSql = "SELECT cod_ctacont as 'Código', des_ctacont as 'Descripción' " & _
                 "FROM CN_PLANCONTABLE WHERE ano= '" & txtAno.Text & "' and cod_ctacont  like '" & Trim(txtCuenta.Text) & "%' ORDER BY cod_ctacont "
                
    Case 2, 3:
            strSql = "SELECT cod_ctacont AS 'Código', " & _
            " des_ctacont as 'Descripción' " & _
            "FROM CN_PLANCONTABLE  " & _
            "WHERE ano= '" & txtAno.Text & "' and DES_CTACONT LIKE '%" & Trim(Me.txtCuentaDes.Text) _
            & "%' ORDER BY 2"
    End Select
    
    With frmBusqGeneral3
        .Caption = "Buscar Cuenta"
        .sQuery = strSql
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
            txtCuentaDes = descripcion
            codigo = "": descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    
errx:
    errores err.Number
End Sub


Private Sub txtPeriodo_GotFocus()
SelectionText txtPeriodo
End Sub

Private Sub txtPeriodo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtCuenta.SetFocus
End If
SoloNumeros txtPeriodo, KeyAscii
End Sub
