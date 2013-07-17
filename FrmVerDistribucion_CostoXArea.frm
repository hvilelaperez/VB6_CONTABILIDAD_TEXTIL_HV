VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Begin VB.Form FrmVerDistribucion_CostoXArea 
   Caption         =   "Distribución Costo por Area"
   ClientHeight    =   5385
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6555
   LinkTopic       =   "Form1"
   ScaleHeight     =   5385
   ScaleWidth      =   6555
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame famDatos 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      ForeColor       =   &H80000008&
      Height          =   1125
      Left            =   135
      TabIndex        =   1
      Top             =   3600
      Width           =   6285
      Begin VB.TextBox txtPorcentaje 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1900
         MaxLength       =   3
         TabIndex        =   6
         Top             =   720
         Width           =   795
      End
      Begin VB.TextBox txtcod_area 
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1900
         MaxLength       =   14
         TabIndex        =   3
         Top             =   300
         Width           =   525
      End
      Begin VB.TextBox txtdes_area 
         Enabled         =   0   'False
         Height          =   315
         Left            =   2520
         TabIndex        =   2
         Top             =   300
         Width           =   3345
      End
      Begin VB.Label lblCod_Item 
         AutoSize        =   -1  'True
         Caption         =   "Porcentaje (%):"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   0
         Left            =   150
         TabIndex        =   7
         Tag             =   "Hilado :"
         Top             =   750
         Width           =   1380
      End
      Begin VB.Label lblCod_Item 
         AutoSize        =   -1  'True
         Caption         =   "Area Costos:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   14
         Left            =   150
         TabIndex        =   4
         Tag             =   "Hilado :"
         Top             =   360
         Width           =   1125
      End
   End
   Begin GridEX20.GridEX gexPlan 
      Height          =   3525
      Left            =   120
      TabIndex        =   0
      Top             =   90
      Width           =   6285
      _ExtentX        =   11086
      _ExtentY        =   6218
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      BackColorBkg    =   -2147483624
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "FrmVerDistribucion_CostoXArea.frx":0000
      FormatStyle(2)  =   "FrmVerDistribucion_CostoXArea.frx":0138
      FormatStyle(3)  =   "FrmVerDistribucion_CostoXArea.frx":01E8
      FormatStyle(4)  =   "FrmVerDistribucion_CostoXArea.frx":029C
      FormatStyle(5)  =   "FrmVerDistribucion_CostoXArea.frx":0374
      FormatStyle(6)  =   "FrmVerDistribucion_CostoXArea.frx":042C
      FormatStyle(7)  =   "FrmVerDistribucion_CostoXArea.frx":050C
      ImageCount      =   0
      PrinterProperties=   "FrmVerDistribucion_CostoXArea.frx":052C
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   615
      Left            =   1492
      TabIndex        =   5
      Top             =   4800
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"FrmVerDistribucion_CostoXArea.frx":0704
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
End
Attribute VB_Name = "FrmVerDistribucion_CostoXArea"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Codigo As String
Public Descripcion As String

Public Ano As String
Public CTA_CONTABLE As String

Private strSQL As String
Private sACCION As String


Private Sub Form_Load()
    CargarDatos
End Sub

Private Sub gexPlan_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    On Error Resume Next
    If gexPlan.RowCount = 0 Then Exit Sub
    LimpiarDatos
    
    txtcod_area.Text = UCase(Trim(gexPlan.Value(gexPlan.Columns("Cod_Area_Costos").Index)))
    txtdes_area.Text = UCase(Trim(gexPlan.Value(gexPlan.Columns("Descripcion").Index)))
    txtPorcentaje.Text = UCase(Trim(gexPlan.Value(gexPlan.Columns("porcentaje").Index)))
End Sub



Private Sub txtcod_area_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If txtcod_area.Text = "" Then
        Call area
    Else
        strSQL = "SELECT Descripcion FROM Costos_Areas WHERE Cod_Area_Costos ='" & txtcod_area.Text & "'"
        txtdes_area = DevuelveCampo(strSQL, cCONNECT)
    End If
    txtPorcentaje.SetFocus
End If


End Sub

Sub area()
Dim oTipo As New frmBusqGeneral
    Dim Rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    oTipo.sQuery = "SELECT Cod_Area_Costos as Codigo, Descripcion  FROM Costos_Areas "
    
    oTipo.CARGAR_DATOS
    oTipo.Show 1
    If Codigo <> "" Then
        txtcod_area.Text = Codigo
        txtdes_area.Text = Descripcion
    End If
    Set oTipo = Nothing
    Set Rs = Nothing

End Sub

'--+-------------------------------------------------------+--
'--> PORCENTAJE
'--+-------------------------------------------------------+--
Private Sub txtporcentaje_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then MantFunc1.SetFocus
End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    txtcod_area.Enabled = True
    txtdes_area.Enabled = True
    txtPorcentaje.Enabled = True
    Select Case UCase(ActionName)
        Case "ADICIONAR"
            sACCION = "I"
            LimpiarDatos
            famDatos.Enabled = True
            txtcod_area.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            
        Case "MODIFICAR"
            If gexPlan.RowCount = 0 Then Exit Sub
            sACCION = "U"
            famDatos.Enabled = True
            txtcod_area.Enabled = False: txtdes_area.Enabled = False
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            
        Case "ELIMINAR"
            If gexPlan.RowCount = 0 Then Exit Sub
            Dim iPos As Integer
            iPos = gexPlan.Row
            If MsgBox("Esta seguro que desea eliminar el registro seleccionado.....", vbYesNo + vbQuestion, "Eliminar") = vbNo Then
                gexPlan.Row = iPos
                gexPlan.SetFocus
                Exit Sub
            End If
            sACCION = "D"
            GuardarDatos
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            
        Case "GRABAR"
            If ValidaDatos = False Then Exit Sub
            If GuardarDatos = False Then Exit Sub
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            Bloquear_Datos
            sACCION = ""
                 
        Case "DESHACER"
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            CargarDatos
            gexPlan.Row = 0
            gexPlan.SetFocus
            famDatos.Enabled = False
            
        Case "SALIR"
            Unload Me
    End Select
End Sub

'************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************
'==> PROCEDIMIENTOS LOCALES
'************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************
Private Sub CargarDatos()
    On Error GoTo SALTO_ERROR
    strSQL = "EXEC  cn_ver_PlanContables_Areas_Costos '" & CTA_CONTABLE & "'"
    With gexPlan
        Set .ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
        .Columns("cod_ctacont").Visible = False
              
        With .Columns("Cod_Area_Costos")
            .Width = 1500
            .Caption = "Cod.Area Costos"
        End With
        With .Columns("Descripcion")
            .Width = 2000
            .Caption = "Descripcion"
        End With
        With .Columns("porcentaje")
            .Width = 1000
            .Caption = "Porc.(%)"
        End With
        If .RowCount = 0 Then LimpiarDatos
    End With
    Exit Sub
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub

Private Sub LimpiarDatos()
    txtcod_area = ""
    txtdes_area = ""
    txtPorcentaje = ""
End Sub

Private Sub Bloquear_Datos()
    txtcod_area.Enabled = False
    txtdes_area.Enabled = False
    txtPorcentaje.Enabled = False
End Sub

Private Function ValidaDatos() As Boolean
    ValidaDatos = False
    If UCase(sACCION) = "I" Then
        If Len(Trim(txtcod_area)) = 0 Then
            MsgBox "No ha indicado el area.....", vbExclamation, Me.Caption
            txtcod_area.SetFocus
            Exit Function
        End If
    End If
    
    If UCase(sACCION) = "I" Or UCase(sACCION) = "U" Then
        If Val(txtPorcentaje) = 0 Then
            MsgBox "El porcentaje debe ser un valor mayor a 0.....", vbExclamation, Me.Caption
            txtPorcentaje.SetFocus
            Exit Function
        End If
    End If
    ValidaDatos = True
End Function

Private Function GuardarDatos() As Boolean
    On Error GoTo SALTO_ERROR
    strSQL = "EXEC cn_up_man_PlanContables_Areas_Costos '" & sACCION & "','" & CTA_CONTABLE & "', '" & Trim(txtcod_area.Text) & "', " & CStr(Val(txtPorcentaje))
    ExecuteCommandSQL cCONNECT, strSQL
    GuardarDatos = True
    Dim iPos As Integer
    iPos = gexPlan.Row
    CargarDatos
    
    Select Case sACCION
        Case "I"
            gexPlan.Row = 0: gexPlan.SetFocus
        Case "U"
            gexPlan.Row = iPos: gexPlan.SetFocus
        Case "D"
            If gexPlan.RowCount > 0 Then
                gexPlan.Row = 0: gexPlan.SetFocus
            End If
    End Select
        
    
    Exit Function
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    GuardarDatos = False
End Function
