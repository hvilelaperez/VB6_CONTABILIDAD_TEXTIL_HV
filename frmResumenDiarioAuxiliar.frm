VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmResumenDiarioAuxiliar 
   Caption         =   "Resumen Diario Auxiliar"
   ClientHeight    =   2070
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7575
   LinkTopic       =   "Form1"
   ScaleHeight     =   2070
   ScaleWidth      =   7575
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Parámetros"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   120
      TabIndex        =   6
      Top             =   120
      Width           =   7335
      Begin VB.TextBox TxtDes_Periodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2775
         TabIndex        =   2
         Top             =   240
         Width           =   3720
      End
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1650
         MaxLength       =   4
         TabIndex        =   0
         Top             =   240
         Width           =   540
      End
      Begin VB.TextBox txtPeriodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2250
         MaxLength       =   2
         TabIndex        =   1
         Top             =   240
         Width           =   360
      End
      Begin VB.TextBox txtCod_Moneda 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1650
         MaxLength       =   4
         TabIndex        =   3
         Text            =   "SOL"
         Top             =   660
         Width           =   540
      End
      Begin VB.TextBox TxtNom_Moneda 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2250
         TabIndex        =   4
         Text            =   "SOLES"
         Top             =   660
         Width           =   4200
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Año / Período:"
         Height          =   195
         Left            =   240
         TabIndex        =   8
         Tag             =   "Document Type"
         Top             =   315
         Width           =   1065
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Moneda:"
         Height          =   195
         Left            =   240
         TabIndex        =   7
         Tag             =   "Document Type"
         Top             =   660
         Width           =   630
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2557
      TabIndex        =   5
      Top             =   1440
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmResumenDiarioAuxiliar.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   6120
      Top             =   1560
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmResumenDiarioAuxiliar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public Codigo As String, Descripcion As String
Dim i As Long, vCadena_Diario As String
Dim sFam As String
Dim ssRuc As String, SDESEMPRESA As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
        Load frmSelecFamilias2
        'frmSelecFamilias.vCod_Almacen = Right(Me.CmbAlmacen, 2)
        frmSelecFamilias2.carga_lista
        frmSelecFamilias2.Show vbModal
        sFam = frmSelecFamilias2.sFam
        Unload frmSelecFamilias2
        If Trim(sFam) = "" Then Exit Sub
        Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub


Sub Reporte()
On Error GoTo err:
Dim oo As Object

Set oo = CreateObject("excel.application")

      strSQL = "SELECT NUM_RUC FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
      ssRuc = Trim(DevuelveCampo(strSQL, cCONNECT))
      
      strSQL = "SELECT des_comp_emp FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
      SDESEMPRESA = Trim(DevuelveCampo(strSQL, cCONNECT))


    strSQL = "CN_GENERA_REPORTE_DIARIO_AUXILIAR '" & txtAno & "','" & txtPeriodo & "','" & sFam & "','" & txtCod_Moneda.Text & "','12'"
    oo.workbooks.Open vRuta & "\RptDiario_Auxiliar.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.run "Reporte", txtAno, Me.txtPeriodo.Text & "-" & TxtDes_Periodo.Text, sFam, Trim(txtCod_Moneda.Text) & "-" & Trim(TxtNom_Moneda.Text), strSQL, cCONNECT



Set oo = Nothing
Exit Sub
err:
    MsgBox err.Description, vbCritical
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
Else
    Call SoloNumeros(txtAno, KeyAscii, False)
End If
End Sub


Private Sub txtPeriodo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_Periodo2
End If
End Sub

Sub Busca_Periodo2()
Dim oTipo As New frmBusqGeneral
    Dim Rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    oTipo.sQuery = "CN_MUESTRA_PERIODOS_TRABAJO '" & txtAno.Text & "','" & txtPeriodo.Text & "'"
    oTipo.Cargar_Datos
    oTipo.Show 1
    If Codigo <> "" Then
        txtPeriodo.Text = Codigo
        TxtDes_Periodo.Text = Descripcion
        FunctButt1.SetFocus
    End If
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Private Sub TxtCod_Moneda_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call MUESTRA_MONEDAS(1)
End If
End Sub

Private Sub txtNom_Moneda_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call MUESTRA_MONEDAS(2)
End If
End Sub

Sub MUESTRA_MONEDAS(Tipo As Integer)
Dim strSQL As String
        
Dim oTipo As New frmBusqGeneral
Dim Rs As New ADODB.Recordset
Set oTipo.oParent = Me

If Tipo = 2 Then
    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA  WHERE FLG_TIPMONDOC IN ('1','2') AND NOM_MONEDA LIKE '" & Trim(TxtNom_Moneda.Text) & "%'"
Else
    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA  WHERE FLG_TIPMONDOC IN ('1','2') AND COD_MONEDA LIKE '" & Trim(txtCod_Moneda.Text) & "%'"
End If
oTipo.Cargar_Datos
oTipo.Show 1
If Codigo <> "" Then
    txtCod_Moneda.Text = Trim(Codigo)
    TxtNom_Moneda.Text = Trim(Descripcion)
    FunctButt1.SetFocus
End If
Codigo = "": Descripcion = ""
Set oTipo = Nothing
Set Rs = Nothing
End Sub
