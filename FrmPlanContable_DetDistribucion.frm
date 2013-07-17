VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Begin VB.Form FrmPlanContable_DetDistribucion 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Plan Contable :  Detalle de Distribución"
   ClientHeight    =   5850
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11580
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5850
   ScaleWidth      =   11580
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   900
      Left            =   0
      TabIndex        =   11
      Top             =   -90
      Width           =   11565
      Begin VB.TextBox txtCuenta 
         Appearance      =   0  'Flat
         BackColor       =   &H80000018&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   720
         TabIndex        =   15
         Top             =   450
         Width           =   1290
      End
      Begin VB.TextBox txtAno 
         Appearance      =   0  'Flat
         BackColor       =   &H80000018&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   90
         MaxLength       =   4
         TabIndex        =   13
         Top             =   450
         Width           =   540
      End
      Begin VB.TextBox txtCuentaDes 
         Appearance      =   0  'Flat
         BackColor       =   &H80000018&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2030
         TabIndex        =   12
         Top             =   450
         Width           =   9330
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "CTA. CONTABLE"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   720
         TabIndex        =   16
         Top             =   240
         Width           =   1305
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "AÑO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   120
         TabIndex        =   14
         Tag             =   "Document Type"
         Top             =   240
         Width           =   345
      End
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   615
      Left            =   7980
      TabIndex        =   9
      Top             =   5220
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"FrmPlanContable_DetDistribucion.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin GridEX20.GridEX gexPlan 
      Height          =   2805
      Left            =   0
      TabIndex        =   10
      Top             =   840
      Width           =   11565
      _ExtentX        =   20399
      _ExtentY        =   4948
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
      FormatStyle(1)  =   "FrmPlanContable_DetDistribucion.frx":01B8
      FormatStyle(2)  =   "FrmPlanContable_DetDistribucion.frx":02F0
      FormatStyle(3)  =   "FrmPlanContable_DetDistribucion.frx":03A0
      FormatStyle(4)  =   "FrmPlanContable_DetDistribucion.frx":0454
      FormatStyle(5)  =   "FrmPlanContable_DetDistribucion.frx":052C
      FormatStyle(6)  =   "FrmPlanContable_DetDistribucion.frx":05E4
      FormatStyle(7)  =   "FrmPlanContable_DetDistribucion.frx":06C4
      ImageCount      =   0
      PrinterProperties=   "FrmPlanContable_DetDistribucion.frx":06E4
   End
   Begin VB.Frame famDatos 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      ForeColor       =   &H80000008&
      Height          =   1605
      Left            =   0
      TabIndex        =   17
      Top             =   3600
      Width           =   11565
      Begin VB.TextBox txtDesLinBalance 
         Height          =   315
         Left            =   8070
         TabIndex        =   8
         Top             =   630
         Width           =   3345
      End
      Begin VB.TextBox txtCodLinBalance 
         Alignment       =   2  'Center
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
         Left            =   7530
         MaxLength       =   14
         TabIndex        =   7
         Top             =   630
         Width           =   525
      End
      Begin VB.TextBox txtDesBalance 
         Height          =   315
         Left            =   8070
         TabIndex        =   6
         Top             =   300
         Width           =   3345
      End
      Begin VB.TextBox txtCodBalance 
         Alignment       =   2  'Center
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
         Left            =   7530
         MaxLength       =   14
         TabIndex        =   5
         Top             =   300
         Width           =   525
      End
      Begin VB.TextBox txtPorcentaje 
         Alignment       =   1  'Right Justify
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
         Left            =   1980
         TabIndex        =   4
         Top             =   1170
         Width           =   795
      End
      Begin VB.TextBox txtDesUnidad 
         Height          =   315
         Left            =   2520
         TabIndex        =   1
         Top             =   300
         Width           =   3345
      End
      Begin VB.TextBox txtCodUnidad 
         Alignment       =   2  'Center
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
         Left            =   1980
         MaxLength       =   14
         TabIndex        =   0
         Top             =   300
         Width           =   525
      End
      Begin VB.TextBox txtDesUnidadProd 
         Height          =   315
         Left            =   2520
         TabIndex        =   3
         Top             =   630
         Width           =   3345
      End
      Begin VB.TextBox txtCodUnidadProd 
         Alignment       =   2  'Center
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
         Left            =   1980
         MaxLength       =   14
         TabIndex        =   2
         Top             =   630
         Width           =   525
      End
      Begin VB.Label Label2 
         BorderStyle     =   1  'Fixed Single
         Height          =   45
         Left            =   150
         TabIndex        =   23
         Top             =   1050
         Width           =   11265
      End
      Begin VB.Label lblCod_Item 
         AutoSize        =   -1  'True
         Caption         =   "Linea de Balance"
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
         Index           =   1
         Left            =   6060
         TabIndex        =   22
         Tag             =   "Hilado :"
         Top             =   690
         Width           =   1455
      End
      Begin VB.Label lblCod_Item 
         AutoSize        =   -1  'True
         Caption         =   "Sección Balance"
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
         Index           =   16
         Left            =   6060
         TabIndex        =   21
         Tag             =   "Hilado :"
         Top             =   360
         Width           =   1395
      End
      Begin VB.Label lblCod_Item 
         AutoSize        =   -1  'True
         Caption         =   "Porcentaje (%)"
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
         TabIndex        =   20
         Tag             =   "Hilado :"
         Top             =   1230
         Width           =   1305
      End
      Begin VB.Label lblCod_Item 
         AutoSize        =   -1  'True
         Caption         =   "Unidad"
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
         TabIndex        =   19
         Tag             =   "Hilado :"
         Top             =   360
         Width           =   585
      End
      Begin VB.Label lblCod_Item 
         AutoSize        =   -1  'True
         Caption         =   "Unidad d Producción"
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
         Index           =   15
         Left            =   150
         TabIndex        =   18
         Tag             =   "Hilado :"
         Top             =   690
         Width           =   1740
      End
   End
End
Attribute VB_Name = "FrmPlanContable_DetDistribucion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public CODIGO As String
Public DESCRIPCION As String

Public ANO As String
Public CTA_CONTABLE As String

Private strSQL As String
Private sACCION As String


Private Sub Form_Load()
    txtAno.Text = ANO
    txtCuenta = CTA_CONTABLE
    CargarDatos
End Sub

Private Sub gexPlan_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    On Error Resume Next
    If gexPlan.RowCount = 0 Then Exit Sub
    LimpiarDatos
    Dim sUnidad As String, sUnidadDeProduccion As String
    Dim sSeccionBalance As String, sLineaBalance As String
    
    sUnidad = UCase(Trim(gexPlan.Value(gexPlan.Columns("UNIDAD").Index)))
    sUnidadDeProduccion = UCase(Trim(gexPlan.Value(gexPlan.Columns("UNIDAD_PRODUCCION").Index)))
    sSeccionBalance = UCase(Trim(gexPlan.Value(gexPlan.Columns("SECCION_BALANCE").Index)))
    sLineaBalance = UCase(Trim(gexPlan.Value(gexPlan.Columns("LINEA_BALANCE").Index)))
    
    
    txtCodUnidad.Text = Left(sUnidad, 2)
    txtDesUnidad.Text = Right(sUnidad, Len(sUnidad) - 3)
    txtCodUnidadProd.Text = Left(sUnidadDeProduccion, 2)
    txtDesUnidadProd.Text = Right(sUnidadDeProduccion, Len(sUnidadDeProduccion) - 3)
    txtCodBalance.Text = Left(sSeccionBalance, 2)
    txtDesBalance.Text = Right(sSeccionBalance, Len(sSeccionBalance) - 3)
    
    txtCodLinBalance.Text = gexPlan.Value(gexPlan.Columns("cod_linea_seccion").Index)
    txtDesLinBalance.Text = gexPlan.Value(gexPlan.Columns("des_linea_seccion").Index)
    
    txtPorcentaje.Text = UCase(Trim(gexPlan.Value(gexPlan.Columns("porcentaje").Index)))
End Sub

'--+-------------------------------------------------------+--
'==> UNIDAD
'--+-------------------------------------------------------+--
Private Sub txtCodUnidad_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCodUnidad.Text) = "" Then Call MUESTRA_UNIDAD(1) _
        Else Call MUESTRA_UNIDAD(2)
    End If
End Sub

Private Sub txtDesUnidad_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtDesUnidad.Text) = "" Then Call MUESTRA_UNIDAD(1) _
        Else Call MUESTRA_UNIDAD(2)
    End If
End Sub

'--+-------------------------------------------------------+--
'==> UNIDAD DE PRODUCCION
'--+-------------------------------------------------------+--
Private Sub txtCodUnidadProd_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCodUnidadProd.Text) = "" Then Call MUESTRA_UNIDAD_PRODUCCION(1) _
        Else Call MUESTRA_UNIDAD_PRODUCCION(2)
    End If
End Sub

Private Sub txtDesUnidadProd_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtDesUnidadProd.Text) = "" Then Call MUESTRA_UNIDAD_PRODUCCION(1) _
        Else Call MUESTRA_UNIDAD_PRODUCCION(2)
    End If
End Sub

'--+-------------------------------------------------------+--
'--> PORCENTAJE
'--+-------------------------------------------------------+--
Private Sub txtPorcentaje_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then MantFunc1.SetFocus
End Sub


'--+-------------------------------------------------------+--
'==> SECCIONES BALANCE
'--+-------------------------------------------------------+--
Private Sub txtCodBalance_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCodBalance.Text) = "" Then Call MUESTRA_SECCIONES_BALANCE(1) _
        Else Call MUESTRA_SECCIONES_BALANCE(2)
    End If
End Sub

Private Sub txtDesBalance_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtDesBalance.Text) = "" Then Call MUESTRA_SECCIONES_BALANCE(1) _
        Else Call MUESTRA_SECCIONES_BALANCE(2)
    End If
End Sub

'--+-------------------------------------------------------+--
'==> LINEA BALANCE
'--+-------------------------------------------------------+--
Private Sub txtCodLinBalance_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCodLinBalance.Text) = "" Then Call MUESTRA_LINEAS_BALANCE(1) _
        Else Call MUESTRA_LINEAS_BALANCE(2)
    End If
End Sub

Private Sub txtDesLinBalance_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtDesLinBalance.Text) = "" Then Call MUESTRA_LINEAS_BALANCE(1) _
        Else Call MUESTRA_LINEAS_BALANCE(2)
    End If
End Sub


Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    txtCodUnidad.Enabled = True: txtDesUnidad.Enabled = True
    txtCodUnidadProd.Enabled = True: txtDesUnidadProd.Enabled = True
    Select Case UCase(ActionName)
        Case "ADICIONAR"
            sACCION = "I"
            LimpiarDatos
            famDatos.Enabled = True
            txtCodUnidad.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            
        Case "MODIFICAR"
            If gexPlan.RowCount = 0 Then Exit Sub
            sACCION = "U"
            famDatos.Enabled = True
            
            txtCodUnidad.Enabled = False: txtDesUnidad.Enabled = False
            txtCodUnidadProd.Enabled = False: txtDesUnidadProd.Enabled = False
            With txtCodBalance
                .SelStart = 0
                .SelLength = Len(txtCodBalance)
                .SetFocus
            End With
            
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
    strSQL = "EXEC  cn_muestra_DISTRIBUCION_CUENTAS_POR_UNIDAD_NEGOCIO '" & ANO & "', '" & CTA_CONTABLE & "'"
    With gexPlan
        Set .ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
        .Columns("ano").Visible = False
        .Columns("cod_ctacont").Visible = False
        .Columns("cod_linea_seccion").Visible = False
              
        
        With .Columns("unidad")
            .Width = 1500
            .Caption = "Unidad"
        End With
        With .Columns("Unidad_Produccion")
            .Width = 1800
            .Caption = "Unidad Producción"
        End With
        With .Columns("Seccion_Balance")
            .Width = 3400
            .Caption = "Sección Balance"
        End With
        With .Columns("des_linea_seccion")
            .Width = 3600
            .Caption = "Linea Balance"
        End With
        With .Columns("porcentaje")
            .Width = 700
            .Caption = "Porc.(%)"
        End With
        If .RowCount = 0 Then LimpiarDatos
    End With
    Exit Sub
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub

Private Sub LimpiarDatos()
    txtCodUnidad = "": txtDesUnidad = ""
    txtCodUnidadProd = "": txtDesUnidadProd = ""
    txtCodBalance = "": txtDesBalance = ""
    txtCodLinBalance = "": txtDesLinBalance = ""
    txtPorcentaje = ""
End Sub

Private Function ValidaDatos() As Boolean
    ValidaDatos = False
    If UCase(sACCION) = "I" Then
        If Len(Trim(txtCodUnidad)) = 0 Then
            MsgBox "No ha indicado la unidad de negocio.....", vbExclamation, Me.Caption
            txtCodUnidad.SetFocus
            Exit Function
        End If
        If Len(Trim(txtCodUnidadProd)) = 0 Then
            MsgBox "No ha indicado la unidad de producción.....", vbExclamation, Me.Caption
            txtCodUnidadProd.SetFocus
            Exit Function
        End If
    End If
    
    If UCase(sACCION) = "I" Or UCase(sACCION) = "U" Then
        If Len(Trim(txtCodBalance)) = 0 Then
            MsgBox "No ha indicado la sección de balance.....", vbExclamation, Me.Caption
            txtCodBalance.SetFocus
            Exit Function
        End If
        If Len(Trim(txtCodLinBalance)) = 0 Then
            MsgBox "No ha indicado la linea de balance.....", vbExclamation, Me.Caption
            txtCodLinBalance.SetFocus
            Exit Function
        End If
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
    strSQL = "EXEC cn_UP_act_DISTRIBUCION_CUENTAS_POR_UNIDAD_NEGOCIO '" & sACCION & "', '" & ANO & "', '" & CTA_CONTABLE & "', '" & txtCodUnidad & "', '" & txtCodUnidadProd & "', '" & txtCodBalance & "', '" & txtCodLinBalance & "', " & CStr(Val(txtPorcentaje))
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


Public Sub MUESTRA_UNIDAD(Opcion As Integer)
    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset
    
    strSQL = " SELECT COD_UNIDAD AS CODIGO, DESCRIPCION FROM CN_UNIDADES_NEGOCIO  WHERE "
    txtCodUnidad = Trim(txtCodUnidad)
    txtDesUnidad = Trim(txtDesUnidad)
    Select Case Opcion
        Case 1: strSQL = strSQL & " COD_UNIDAD like '%" & Trim(txtCodUnidad.Text) & "%'"
        Case 2: strSQL = strSQL & " DESCRIPCION  like '%" & Trim(txtDesUnidad.Text) & "%'"
    End Select
    
    txtCodUnidad = "": txtDesUnidad = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL: .Cargar_Datos
        
        CODIGO = "": DESCRIPCION = ""
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            CODIGO = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            DESCRIPCION = .DGridLista.Value(.DGridLista.Columns("descripcion").Index)
        ElseIf .DGridLista.RowCount = 0 Then
            MsgBox "No se han encontrado registrados.....", vbExclamation, Me.Caption
        End If
        
        If CODIGO <> "" Then
            txtCodUnidad = RTrim(CODIGO)
            txtDesUnidad = RTrim(DESCRIPCION)
        End If
        
        txtCodUnidadProd = ""
        txtDesUnidadProd = ""
        
        txtCodUnidadProd.SetFocus
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Public Sub MUESTRA_UNIDAD_PRODUCCION(Opcion As Integer)
    If Len(Trim(txtCodUnidad)) = 0 Then
        MsgBox "Debe de ingresar la unidad para poder hacer el filtro" & vbNewLine & _
               "de unidades de producción.....", vbExclamation, Me.Caption
        txtCodUnidad.SetFocus
        txtDesUnidad = ""
        Exit Sub
    End If

    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset
    
    strSQL = "SELECT COD_UNIDAD_PRODUCCION AS CODIGO, DESCRIPCION  FROM CN_UNIDADES_NEGOCIO_DETALLE WHERE COD_UNIDAD = '" & txtCodUnidad & "' AND "
    txtCodUnidadProd = Trim(txtCodUnidadProd)
    txtDesUnidadProd = Trim(txtDesUnidadProd)
    Select Case Opcion
        Case 1: strSQL = strSQL & " COD_UNIDAD_PRODUCCION like '%" & Trim(txtCodUnidadProd.Text) & "%'"
        Case 2: strSQL = strSQL & " DESCRIPCION  like '%" & Trim(txtDesUnidadProd.Text) & "%'"
    End Select
    
    txtCodUnidadProd = "": txtDesUnidadProd = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL: .Cargar_Datos
        
        CODIGO = "": DESCRIPCION = ""
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            CODIGO = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            DESCRIPCION = .DGridLista.Value(.DGridLista.Columns("DESCRIPCIoN").Index)
        ElseIf .DGridLista.RowCount = 0 Then
            MsgBox "No se han encontrado registrados.....", vbExclamation, Me.Caption
        End If
        
        If CODIGO <> "" Then
            txtCodUnidadProd = RTrim(CODIGO)
            txtDesUnidadProd = RTrim(DESCRIPCION)
        End If
        txtCodBalance.SetFocus
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Public Sub MUESTRA_SECCIONES_BALANCE(Opcion As Integer)
    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset
    
    strSQL = "SELECT COD_SECCION_BALANCE AS CODIGO, DESCRIPCION FROM CN_SECCION_BALANCE WHERE "
    txtCodBalance = Trim(txtCodBalance)
    txtDesBalance = Trim(txtDesBalance)
    Select Case Opcion
        Case 1: strSQL = strSQL & " COD_SECCION_BALANCE like '%" & Trim(txtCodBalance.Text) & "%' ORDER BY ORDEN"
        Case 2: strSQL = strSQL & " DESCRIPCION  like '%" & Trim(txtDesBalance.Text) & "%' ORDER BY ORDEN"
    End Select
    
    txtCodBalance = "": txtDesBalance = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL: .Cargar_Datos
        
        CODIGO = "": DESCRIPCION = ""
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            CODIGO = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            DESCRIPCION = .DGridLista.Value(.DGridLista.Columns("DESCRIPCION").Index)
        ElseIf .DGridLista.RowCount = 0 Then
            MsgBox "No se han encontrado registrados.....", vbExclamation, Me.Caption
        End If
        
        If CODIGO <> "" Then
            txtCodBalance = RTrim(CODIGO)
            txtDesBalance = RTrim(DESCRIPCION)
        End If
        
        txtCodLinBalance = ""
        txtDesLinBalance = ""
        
        txtCodLinBalance.SetFocus
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


Public Sub MUESTRA_LINEAS_BALANCE(Opcion As Integer)
     If Len(Trim(txtCodBalance)) = 0 Then
        MsgBox "Debe de ingresar la sección de balance para poder hacer el" & vbNewLine & _
               "filtro de lineas de balance.....", vbExclamation, Me.Caption
        txtCodBalance.SetFocus
        txtDesBalance.Text = ""
        Exit Sub
    End If

    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset
    
    strSQL = "SELECT LINEA_SECCION AS CODIGO, DESCRIPCION FROM Cn_Seccion_Balance_Lineas WHERE COD_SECCION_BALANCE = '" & txtCodBalance.Text & "' AND "
    txtCodLinBalance = Trim(txtCodLinBalance)
    txtDesLinBalance = Trim(txtDesLinBalance)
    Select Case Opcion
        Case 1: strSQL = strSQL & " LINEA_SECCION like '%" & Trim(txtCodLinBalance.Text) & "%'"
        Case 2: strSQL = strSQL & " DESCRIPCION  like '%" & Trim(txtDesLinBalance.Text) & "%'"
    End Select
    
    txtCodLinBalance = "": txtDesLinBalance = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL: .Cargar_Datos
        
        CODIGO = "": DESCRIPCION = ""
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            CODIGO = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            DESCRIPCION = .DGridLista.Value(.DGridLista.Columns("DESCRIPCION").Index)
        ElseIf .DGridLista.RowCount = 0 Then
            MsgBox "No se han encontrado registrados para la sección indicada.....", vbExclamation, Me.Caption
        End If
        
        If CODIGO <> "" Then
            txtCodLinBalance = RTrim(CODIGO)
            txtDesLinBalance = RTrim(DESCRIPCION)
        End If
        txtPorcentaje.SetFocus
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub
