VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form FrmAnalitica_Cuenta 
   Caption         =   "Analitica por Cuenta"
   ClientHeight    =   1950
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9060
   LinkTopic       =   "Form1"
   ScaleHeight     =   1950
   ScaleWidth      =   9060
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TxtCod_TipAnexo 
      Height          =   285
      Left            =   1560
      TabIndex        =   3
      Top             =   840
      Width           =   375
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3000
      TabIndex        =   7
      Top             =   1320
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmAnalitica_Cuenta.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.TextBox TxtDes_Anexo 
      Height          =   285
      Left            =   6000
      TabIndex        =   6
      Top             =   840
      Width           =   2775
   End
   Begin VB.TextBox TxtRuc 
      Height          =   285
      Left            =   3240
      TabIndex        =   5
      Top             =   840
      Width           =   1335
   End
   Begin VB.TextBox TxtDes_Cuenta 
      Height          =   285
      Left            =   2640
      TabIndex        =   2
      Top             =   480
      Width           =   6135
   End
   Begin VB.TextBox TxtCod_Anexo 
      Height          =   285
      Left            =   1920
      TabIndex        =   4
      Top             =   840
      Width           =   735
   End
   Begin VB.TextBox TxtCod_Cuenta 
      Height          =   285
      Left            =   1560
      TabIndex        =   1
      Top             =   480
      Width           =   1095
   End
   Begin VB.TextBox TxtAnio 
      Height          =   285
      Left            =   1560
      TabIndex        =   0
      Top             =   120
      Width           =   1095
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label5 
      Caption         =   "Descripción :"
      Height          =   255
      Left            =   4800
      TabIndex        =   12
      Top             =   840
      Width           =   975
   End
   Begin VB.Label Label4 
      Caption         =   "RUC :"
      Height          =   255
      Left            =   2760
      TabIndex        =   11
      Top             =   840
      Width           =   615
   End
   Begin VB.Label Label3 
      Caption         =   "Anexo :"
      Height          =   255
      Left            =   120
      TabIndex        =   10
      Top             =   840
      Width           =   615
   End
   Begin VB.Label Label2 
      Caption         =   "Cuenta Contable :"
      Height          =   255
      Left            =   120
      TabIndex        =   9
      Top             =   480
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "Año :"
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   120
      Width           =   495
   End
End
Attribute VB_Name = "FrmAnalitica_Cuenta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo, Descripcion As String
Public TipoADD As String



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Reporte
        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Private Sub TxtAnio_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 13 Then
        
        SendKeys "{TAB}"
    End If
    SoloNumeros TxtAnio, KeyAscii, False, 0, 4
End Sub

Private Sub Reporte()

On Error GoTo Fin

Dim oo As Object, vRutaLogo As String
Dim STRSQL As String
Dim oRs As ADODB.Recordset
    
    
    STRSQL = "EXEC cn_consulta_mov_por_cuenta_proveedor '" & TxtAnio.Text & "','" & TxtCod_Cuenta.Text & "','" & TxtCod_TipAnexo.Text & "','" & TxtCod_Anexo.Text & "'"
    
    
    
    
    Set oRs = GetRecordset(cCONNECT, STRSQL)
    
    If oRs.RecordCount = 0 Then
        MsgBox "No Existen Registros"
        Exit Sub
    End If
    
    STRSQL = "SELECT Ruta_Logo From SEGURIDAD..SEG_EMPRESAS " & _
             "WHERE Cod_Empresa = '" & vemp & "'"
    vRutaLogo = DevuelveCampo(STRSQL, cCONNECT)
    
    Screen.MousePointer = 11
    
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open vRuta & "\rptAnalitica_por_Cuenta.XLTM"
    
    oo.DisplayAlerts = False
    oo.Visible = True
    oo.Run "REPORTE", vRutaLogo, oRs, "AÑO : " & TxtAnio.Text, TxtCod_Cuenta.Text & " - " & TxtDes_Cuenta.Text, TxtCod_TipAnexo.Text & " - " & TxtCod_Anexo.Text, TxtRuc.Text, TxtDes_Anexo.Text
    
    
            
    Screen.MousePointer = vbNormal
    Set oo = Nothing
Exit Sub
Fin:
    Screen.MousePointer = vbNormal
    MsgBox err.Description
End Sub


Private Sub Buscar_Cuenta_Contable(Opcion As Integer)
On Error GoTo Fin
Dim rstAux As ADODB.Recordset, STRSQL As String
    
    Select Case Opcion
    Case 1: STRSQL = "select Cod_CtaCont,Des_CtaCont from CN_PLANCONTABlE where ano='" & TxtAnio.Text & "' and  Cod_CtaCont like '%" & TxtCod_Cuenta.Text & "%'"
    Case 2: STRSQL = "select Cod_CtaCont,Des_CtaCont from CN_PLANCONTABlE where ano='" & TxtAnio.Text & "' and  des_CtaCont like '%" & TxtDes_Cuenta.Text & "%'"
    End Select
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = STRSQL
        .CARGAR_DATOS
        
        Me.Codigo = ""
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then
          .Show vbModal
        ElseIf rstAux.RecordCount = 1 Then
            Codigo = Trim(rstAux!Cod_CtaCont)
            Descripcion = Trim(rstAux!Des_CtaCont)
            
            
        Else
        
          Me.Codigo = ".."
        End If
        
        If Me.Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCod_Cuenta.Text = Trim(Codigo)
            TxtDes_Cuenta.Text = Trim(Descripcion)
            Select Case Opcion
            Case 1: SendKeys "{TAB}": SendKeys "{TAB}"
            Case 2: SendKeys "{TAB}"
            End Select
        Else
            SendKeys "{TAB}"
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Resume
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly
End Sub


Private Sub Buscar_Anexos(Opcion As Integer)
On Error GoTo Fin
Dim rstAux As ADODB.Recordset, STRSQL As String
    
    Select Case Opcion
    Case 1: STRSQL = "select Cod_Anxo,Des_Anexo,Num_Ruc from CN_ANEXOSCONTABLES where Cod_Anxo like '%" & TxtCod_Anexo.Text & "%'"
    Case 2: STRSQL = "select Cod_Anxo,Des_Anexo,Num_Ruc from CN_ANEXOSCONTABLES where Des_Anexo like '%" & TxtDes_Anexo.Text & "%'"
    Case 3: STRSQL = "select Cod_Anxo,Des_Anexo,Num_Ruc from CN_ANEXOSCONTABLES where Num_Ruc like '%" & TxtRuc.Text & "%'"
    End Select
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = STRSQL
        .CARGAR_DATOS
        
        Me.Codigo = ""
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then
          .Show vbModal
        ElseIf rstAux.RecordCount = 1 Then
            Codigo = Trim(rstAux!Cod_CtaCont)
            Descripcion = Trim(rstAux!Des_CtaCont)
            TipoADD = Trim(rstAux!Num_Ruc)
        Else
        
          Me.Codigo = ".."
        End If
        
        If Me.Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCod_Anexo.Text = Trim(Codigo)
            TxtDes_Anexo.Text = Trim(Descripcion)
            TxtRuc.Text = Trim(TipoADD)
            Select Case Opcion
            Case 1: SendKeys "{TAB}": SendKeys "{TAB}"
            Case 2: SendKeys "{TAB}"
            Case 3: SendKeys "{TAB}"
            End Select
        Else
            SendKeys "{TAB}"
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Resume
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly
End Sub



Private Sub TxtCod_Anexo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Buscar_Anexos 1
    End If
End Sub

Private Sub TxtCod_Cuenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Buscar_Cuenta_Contable 1
    End If
End Sub





Private Sub TxtCod_TipAnexo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        SendKeys "{TAB}"
    End If
End Sub

Private Sub TxtDes_Anexo_Change()
    If KeyAscii = 13 Then
        Buscar_Anexos 3
    End If
End Sub

Private Sub TxtDes_Cuenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Buscar_Cuenta_Contable 2
    End If
End Sub

Private Sub TxtRuc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Buscar_Anexos 2
    End If
End Sub
