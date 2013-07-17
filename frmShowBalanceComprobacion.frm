VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmShowBalanceComprobacion 
   Caption         =   "Balance de Comprobacion"
   ClientHeight    =   2610
   ClientLeft      =   3915
   ClientTop       =   1545
   ClientWidth     =   3990
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   2610
   ScaleWidth      =   3990
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame1 
      Height          =   1725
      Left            =   45
      TabIndex        =   6
      Top             =   15
      Width           =   3870
      Begin VB.TextBox txtCod_Moneda 
         Height          =   285
         Left            =   1425
         TabIndex        =   2
         Top             =   705
         Width           =   615
      End
      Begin VB.TextBox txtNom_Moneda 
         Height          =   285
         Left            =   2055
         TabIndex        =   3
         Top             =   705
         Width           =   1680
      End
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1425
         MaxLength       =   4
         TabIndex        =   0
         Top             =   240
         Width           =   615
      End
      Begin VB.TextBox txtPeriodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2040
         MaxLength       =   2
         TabIndex        =   1
         Top             =   240
         Width           =   480
      End
      Begin VB.TextBox txtNro_Digitos 
         Height          =   285
         Left            =   1425
         MaxLength       =   1
         TabIndex        =   4
         Top             =   1185
         Width           =   570
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Moneda"
         Height          =   195
         Left            =   150
         TabIndex        =   9
         Top             =   735
         Width           =   585
      End
      Begin VB.Label Label1 
         Caption         =   "Año / Período"
         Height          =   210
         Left            =   120
         TabIndex        =   8
         Tag             =   "Document Type"
         Top             =   270
         Width           =   1230
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Nro Digitos"
         Height          =   195
         Left            =   120
         TabIndex        =   7
         Top             =   1230
         Width           =   780
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   525
      Left            =   720
      TabIndex        =   5
      Top             =   1920
      Width           =   2490
      _ExtentX        =   4392
      _ExtentY        =   926
      Custom          =   "0~0~IMPRIMIR~True~True~&Imprimir~0~0~~~0~True~False~&Imprimir~~1~0~SALIR~True~True~&Salir~1~0~3~~0~False~False~&Salir~"
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   500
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
Attribute VB_Name = "frmShowBalanceComprobacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String

Private Sub Form_Load()
    txtAno = sAnoContableVigente
    txtPeriodo = sPeriodoContableVigente
    
    txtCod_Moneda.Text = "SOL"
    txtNom_Moneda.Text = "SOLES"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
      Case "IMPRIMIR"
          Call Reporte
      Case "SALIR"
          Unload Me
    End Select
End Sub

Private Sub TxtAno_GotFocus()
  SelectionText txtAno
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtNom_Moneda_KeyPress(KeyAscii As Integer)
  If KeyAscii = vbKeyReturn Then Call MUESTRA_MONEDAS(2)
End Sub

Private Sub txtNro_Digitos_Change()
  SelectionText txtNro_Digitos
End Sub

Private Sub txtNro_Digitos_KeyPress(KeyAscii As Integer)
  If KeyAscii = vbKeyReturn Then If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtPeriodo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then If KeyAscii = 13 Then SendKeys "{TAB}"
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
                SendKeys "{TAB}"
                SendKeys "{TAB}"
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA  WHERE NOM_MONEDA LIKE '" & Trim(txtNom_Moneda.Text) & "%'"
                Else
                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA "
                End If
                
                oTipo.Cargar_Datos
                oTipo.Show 1
                If Codigo <> "" Then
                    txtCod_Moneda.Text = Trim(Codigo)
                    txtNom_Moneda.Text = Trim(Descripcion)
                    SendKeys "{TAB}"
                End If
                Codigo = "": Descripcion = ""
                Set oTipo = Nothing
                Set Rs = Nothing
    End Select
End Sub

Private Sub Reporte()

Dim oo As Object, Rs As New ADODB.Recordset
Dim Ruta As String, sSQL As String
On Error GoTo errReporte

sSQL = "CN_Muestra_Balance_ComprobacionPrincipal '" & txtAno & "','" & txtPeriodo & "','" & txtCod_Moneda & "','" & txtNro_Digitos & "'"

Set Rs = CargarRecordSetDesconectado(sSQL, cCONNECT)

Ruta = vRuta & "\RptBalanceComprobacionFinal.XLT"
Set oo = CreateObject("excel.application")
oo.workbooks.Open Ruta
oo.Visible = False
oo.DisplayAlerts = False
oo.run "Reporte", Rs, "BALANCE COMPROBACION " & Trim(txtAno.Text) & " / " & Trim(txtPeriodo.Text) & " - " & Trim(txtNom_Moneda.Text), CDate("01/" & IIf(CInt(txtPeriodo) + 1 = 13, 1, CInt(txtPeriodo) + 1) & "/" & txtPeriodo) - 1
oo.Visible = True
Set oo = Nothing

Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Voucher Finanzas"
End Sub
