VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmDistAnoMes 
   Caption         =   "Centro de Costos"
   ClientHeight    =   1440
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5700
   LinkTopic       =   "Form1"
   ScaleHeight     =   1440
   ScaleWidth      =   5700
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtPeriodo2 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   4680
      MaxLength       =   2
      TabIndex        =   1
      Text            =   "12"
      Top             =   240
      Width           =   360
   End
   Begin VB.TextBox txtPeriodo1 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   2880
      MaxLength       =   2
      TabIndex        =   0
      Text            =   "01"
      Top             =   240
      Width           =   360
   End
   Begin VB.TextBox txtAno 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   855
      MaxLength       =   4
      TabIndex        =   3
      Text            =   "2007"
      Top             =   240
      Width           =   660
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1620
      TabIndex        =   2
      Top             =   780
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmDistAnoMes.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Label Label3 
      Caption         =   "Mes Final : "
      Height          =   210
      Left            =   3840
      TabIndex        =   6
      Tag             =   "Document Type"
      Top             =   240
      Width           =   870
   End
   Begin VB.Label Label2 
      Caption         =   "Mes Inicial : "
      Height          =   210
      Left            =   1920
      TabIndex        =   5
      Tag             =   "Document Type"
      Top             =   240
      Width           =   870
   End
   Begin VB.Label Label1 
      Caption         =   "Año:"
      Height          =   210
      Left            =   345
      TabIndex        =   4
      Tag             =   "Document Type"
      Top             =   240
      Width           =   390
   End
End
Attribute VB_Name = "frmDistAnoMes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public Moneda As String
Public CXC As String
Public oParent As Object
Dim strSQL  As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Grabar
        Case "CANCELAR"
            Unload Me
    End Select
End Sub


Private Sub Grabar()
Dim oo As Object
Dim Ruta As String, Rs As New ADODB.Recordset
On Error GoTo errReporte

If txtPeriodo2 = "" Or txtPeriodo1 = "" Or txtPeriodo1 = "00" Then
  MsgBox "Ingrese un Periodo", vbInformation, "AVISO"
  Exit Sub
End If



Set Rs = CargarRecordSetDesconectado("CN_Consulta_Distribucion_Carga_por_Naturaleza '" & txtAno & "','" & txtPeriodo1 & "','" & Moneda & "','" & CXC & "','','2' ,'" & txtPeriodo2 & "' ", cCONNECT)

If Rs.BOF And Rs.EOF Then
  MsgBox "No hay Registro q Imprimir", vbInformation, "AVISO"
  Exit Sub
End If

Ruta = vRuta & "\rpContaCentroCostos2.XLT"
Set oo = CreateObject("excel.application")
oo.workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False
oo.run "Reporte", Rs, "DISTRIBUCION ACUMULADA DE CARGAS POR NATURALEZA DEL AÑO " & txtAno.Text & " PERIODOS " & txtPeriodo1.Text & " - " & txtPeriodo2.Text
Set oo = Nothing

Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Reporte"

End Sub

Private Sub TxtPeriodo1_Gotfocus()
    SelectionText txtPeriodo1
End Sub
Private Sub txtPeriodo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If txtPeriodo1.Text <> "" Then
            txtPeriodo1 = StrZero(txtPeriodo1, 2)
            txtPeriodo2.SetFocus
        Else
            BUSCA_PERIODOS_TRABAJO
        End If
    End If
End Sub
Private Sub txtPeriodo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If txtPeriodo2.Text <> "" Then
            txtPeriodo2 = StrZero(txtPeriodo2, 2)
            FunctButt1.SetFocus
        Else
            BUSCA_PERIODOS_TRABAJO2
        End If
    End If
End Sub
Private Sub TxtPeriodo2_Gotfocus()
    SelectionText txtPeriodo2
End Sub


Private Sub BUSCA_PERIODOS_TRABAJO()
On Error GoTo errx
Dim strSQL  As String

    strSQL = " CN_MUESTRA_PERIODOS_TRABAJO '" & txtAno.Text & "'"
                    
    With frmBusqGeneral3
        .Caption = "Buscar Cuenta"
        .sQuery = strSQL
        .Cargar_Datos
        Set .oParent = Me
        
        .gexLista.Columns("Periodo").Caption = "Periodo"
        .gexLista.Columns("Nom_Periodo").Caption = "Nomre de Periodo"
        
        .gexLista.Columns("Nom_Periodo").Width = 4800
                
        If .gexLista.RowCount > 1 Then
            .Show vbModal
        Else
            Codigo = .gexLista.Value(.gexLista.Columns("Periodo").Index)
            Descripcion = .gexLista.Value(.gexLista.Columns("Nom_Periodo").Index)
        End If
            
        
        If .gexLista.RowCount > 0 And Not .bCancel Then
            txtPeriodo1 = Codigo
            txtPeriodo2.SetFocus
            Codigo = "": Descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    
errx:
    errores err.Number
End Sub



Private Sub BUSCA_PERIODOS_TRABAJO2()
On Error GoTo errx
Dim strSQL  As String

    strSQL = " CN_MUESTRA_PERIODOS_TRABAJO '" & txtAno.Text & "'"
                    
    With frmBusqGeneral3
        .Caption = "Buscar Cuenta"
        .sQuery = strSQL
        .Cargar_Datos
        Set .oParent = Me
        
        .gexLista.Columns("Periodo").Caption = "Periodo"
        .gexLista.Columns("Nom_Periodo").Caption = "Nomre de Periodo"
        
        .gexLista.Columns("Nom_Periodo").Width = 4800
                
        If .gexLista.RowCount > 1 Then
            .Show vbModal
        Else
            Codigo = .gexLista.Value(.gexLista.Columns("Periodo").Index)
            Descripcion = .gexLista.Value(.gexLista.Columns("Nom_Periodo").Index)
        End If
            
        
        If .gexLista.RowCount > 0 And Not .bCancel Then
            txtPeriodo2 = Codigo
            FunctButt1.SetFocus
            Codigo = "": Descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    
errx:
    errores err.Number
End Sub


