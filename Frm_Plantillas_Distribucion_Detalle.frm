VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "Mantenimientos.ocx"
Begin VB.Form Frm_Plantillas_Distribucion_Detalle 
   Caption         =   "Plantillas Distribucion Centros Costos Detalle"
   ClientHeight    =   5625
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6135
   LinkTopic       =   "Form1"
   ScaleHeight     =   5625
   ScaleWidth      =   6135
   StartUpPosition =   3  'Windows Default
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   1320
      TabIndex        =   8
      Top             =   4920
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"Frm_Plantillas_Distribucion_Detalle.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin VB.Frame Frame1 
      Height          =   1575
      Left            =   240
      TabIndex        =   3
      Top             =   3240
      Width           =   5655
      Begin VB.TextBox txtcod_cta_contable 
         Height          =   285
         Left            =   2160
         MaxLength       =   14
         TabIndex        =   9
         Top             =   1065
         Width           =   1335
      End
      Begin VB.TextBox txtporcentaje 
         Height          =   285
         Left            =   4080
         TabIndex        =   7
         Text            =   "0"
         Top             =   600
         Width           =   975
      End
      Begin VB.TextBox txtdesc_centro_costo 
         Height          =   285
         Left            =   960
         TabIndex        =   5
         Top             =   600
         Width           =   2535
      End
      Begin VB.TextBox txtcod_centro_costo 
         Height          =   285
         Left            =   240
         TabIndex        =   4
         Top             =   600
         Width           =   735
      End
      Begin VB.Label Label4 
         Caption         =   "Centro Costos"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   11
         Top             =   360
         Width           =   1815
      End
      Begin VB.Label Label2 
         Caption         =   "Codigo Cta Contable"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   10
         Top             =   1080
         Width           =   1815
      End
      Begin VB.Label Label3 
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
         Height          =   255
         Left            =   4080
         TabIndex        =   6
         Top             =   360
         Width           =   1335
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   2295
      Left            =   120
      TabIndex        =   0
      Top             =   840
      Width           =   5895
      _ExtentX        =   10398
      _ExtentY        =   4048
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_Plantillas_Distribucion_Detalle.frx":01A6
      Column(2)       =   "Frm_Plantillas_Distribucion_Detalle.frx":026E
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_Plantillas_Distribucion_Detalle.frx":0312
      FormatStyle(2)  =   "Frm_Plantillas_Distribucion_Detalle.frx":044A
      FormatStyle(3)  =   "Frm_Plantillas_Distribucion_Detalle.frx":04FA
      FormatStyle(4)  =   "Frm_Plantillas_Distribucion_Detalle.frx":05AE
      FormatStyle(5)  =   "Frm_Plantillas_Distribucion_Detalle.frx":0686
      FormatStyle(6)  =   "Frm_Plantillas_Distribucion_Detalle.frx":073E
      ImageCount      =   0
      PrinterProperties=   "Frm_Plantillas_Distribucion_Detalle.frx":081E
   End
   Begin VB.Label lblplantilla 
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3120
      TabIndex        =   2
      Top             =   195
      Width           =   2295
   End
   Begin VB.Label Label1 
      Caption         =   "Plantilla Descripción:"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   360
      TabIndex        =   1
      Top             =   240
      Width           =   2775
   End
End
Attribute VB_Name = "Frm_Plantillas_Distribucion_Detalle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Id_Plantilla_Centros_Costos As String
Public Descripcion1 As String
Public Codigo As String
Public Descripcion As String
Public oParent As Object
Dim sACCION As String
Dim SID1 As String

Private Sub Form_Load()
Me.Frame1.Enabled = False
HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
Me.txtporcentaje.Text = Format(txtporcentaje.Text, "###0.00")
Me.MantFunc1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
'AButons H
End Sub

Function AButons(ByVal opt As String)
If opt = "A" Then
    Me.txtcod_centro_costo.Enabled = True
    Me.txtdesc_centro_costo.Enabled = True
    Me.txtporcentaje.Enabled = True
Else
    Me.txtcod_centro_costo.Enabled = False
    Me.txtdesc_centro_costo.Enabled = False
    Me.txtporcentaje.Enabled = False
End If
End Function

Sub BuscarDetalle()
On Error GoTo fall
    Dim strSQL As String
    Dim adors As ADODB.Recordset
    strSQL = "CN_MUESTRA_PLANTILLAS_CENTROS_COSTOS_DETALLE " & Me.Id_Plantilla_Centros_Costos & ""
    Set adors = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Set Me.GridEX1.ADORecordset = adors
    
    Me.GridEX1.Columns("Id_Plantilla_Centros_Costos").Width = 0
    Me.GridEX1.Columns("Id_Plantilla_Centros_Costos").Caption = "ID"
    Me.GridEX1.Columns("Cod_CenCost").Width = 1000
    Me.GridEX1.Columns("Cod_CenCost").Caption = "Cod CenCost"
    Me.GridEX1.Columns("Des_CenCost").Width = 3800
    Me.GridEX1.Columns("Des_CenCost").Caption = "Descripcion Centro Costos"
    Me.GridEX1.Columns("Porcentaje").Width = 1000
    Exit Sub
fall:
    Set adors = Nothing
End Sub

Function Buscar_CentroCostos(ByVal tipo As Integer)
Dim strSQL As String
    Select Case tipo
        Case 1:
                strSQL = "SELECT Des_CenCost from TG_CENCOSTO where Cod_CenCost = '" & Me.txtcod_centro_costo.Text & "'"
                Me.txtdesc_centro_costo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                Me.txtporcentaje.SetFocus
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                If tipo = 2 Then
                    oTipo.sQuery = "SELECT Cod_CenCost as Código, Des_CenCost as Descripción FROM TG_CENCOSTO  WHERE Des_CenCost LIKE '" & Trim(Me.txtdesc_centro_costo.Text) & "%'"
                Else
                    oTipo.sQuery = "SELECT Cod_CenCost as Código, Des_CenCost as Descripción FROM TG_CENCOSTO "
                End If
                
                oTipo.CARGAR_DATOS
                oTipo.Show 1
                If Codigo <> "" Then
                    Me.txtcod_centro_costo.Text = Trim(Codigo)
                    Me.txtdesc_centro_costo.Text = Trim(Descripcion)
                    Me.txtporcentaje.SetFocus
                End If
                Codigo = "": Descripcion = ""
                Set oTipo = Nothing
                Set Rs = Nothing
    End Select
End Function

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            sACCION = "I"
            LIMPIA_DATOS
            Me.Frame1.Enabled = True
            Me.txtcod_centro_costo.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "MODIFICAR"
            If Me.GridEX1.RowCount = 0 Then Exit Sub
            SID1 = GridEX1.Value(GridEX1.Columns("Cod_CenCost").Index)
            sACCION = "U"
            Me.Frame1.Enabled = True
            CARGAR_DATOS
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "ELIMINAR"
            If Me.GridEX1.RowCount = 0 Then Exit Sub
            vMessage = MsgBox("Esta seguro que desea Eliminar el Registro", vbYesNo, "Eliminar")
            If vMessage = vbYes Then
                sACCION = "D"
                SALVAR_DATOS
            End If
            BuscarDetalle
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
        Case "GRABAR"
                If VALIDA = False Then Exit Sub
                 If SALVAR_DATOS = False Then Exit Sub
                 HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
                 'Me.MantFunc1.SetFocus
                 LIMPIA_DATOS
                 sACCION = ""
                 Me.Frame1.Enabled = False
                 BuscarDetalle
                 Call Me.GridEX1.Find(Me.GridEX1.Columns("Cod_CenCost").Index, jgexEqual, SID1)
        Case "DESHACER"
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            BuscarDetalle
            LIMPIA_DATOS
            Me.Frame1.Enabled = False
        Case "SALIR"
            Unload Me
    End Select
End Sub

Sub CARGAR_DATOS()
Me.txtcod_centro_costo.Text = Me.GridEX1.Value(Me.GridEX1.Columns("Cod_CenCost").Index)
Me.txtdesc_centro_costo.Text = Me.GridEX1.Value(Me.GridEX1.Columns("Des_CenCost").Index)
Me.txtporcentaje.Text = Me.GridEX1.Value(Me.GridEX1.Columns("Porcentaje").Index)
End Sub

Function SALVAR_DATOS() As Boolean
On Error GoTo fall
Dim strSQL As String
    If sACCION = "I" Then
        strSQL = "CN_UP_PLANTILLAS_CENTROS_COSTOS_DETALLE '" & sACCION & "'," & Me.Id_Plantilla_Centros_Costos & ",'" & Trim(Me.txtcod_centro_costo.Text) & "'," & Trim(Me.txtporcentaje.Text) & ",'" & Trim(Me.txtcod_cta_contable.Text) & "'"
    End If
    If sACCION = "U" Then
        strSQL = "CN_UP_PLANTILLAS_CENTROS_COSTOS_DETALLE '" & sACCION & "'," & Me.Id_Plantilla_Centros_Costos & ",'" & Trim(Me.txtcod_centro_costo.Text) & "'," & Trim(Me.txtporcentaje.Text) & ",'" & Trim(Me.txtcod_cta_contable.Text) & "'"
    End If
    If sACCION = "D" Then
        strSQL = "CN_UP_PLANTILLAS_CENTROS_COSTOS_DETALLE '" & sACCION & "'," & Me.Id_Plantilla_Centros_Costos & ",'" & Trim(Me.GridEX1.Value(Me.GridEX1.Columns("Cod_CenCost").Index)) & "',0,'" & Trim(Me.txtcod_cta_contable.Text) & "'"
    End If
    ExecuteCommandSQL cCONNECT, strSQL
    SALVAR_DATOS = True
Exit Function
fall:
    SALVAR_DATOS = False
    MsgBox err.Description
End Function

Function VALIDA() As Boolean
If Me.txtcod_centro_costo.Text = "" Then
    MsgBox "Agregar el Centro de Costo", vbCritical + vbInformation, "Mensaje del Sistema"
    Me.txtcod_centro_costo.SetFocus
    VALIDA = False
    Exit Function
    HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
End If
If Me.txtporcentaje.Text = "" Then
    MsgBox "Agregar el Porcentaje", vbCritical + vbInformation, "Mensaje del Sistema"
    Me.txtporcentaje.SetFocus
    VALIDA = False
    Exit Function
    HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
End If
VALIDA = True
End Function

Sub LIMPIA_DATOS()
Me.txtcod_centro_costo.Text = ""
Me.txtdesc_centro_costo.Text = ""
Me.txtporcentaje = Format(0, "###0.00")
End Sub

Private Sub txtcod_centro_costo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Me.txtcod_centro_costo.Text = "" Then
        Buscar_CentroCostos 3
    Else
        Buscar_CentroCostos 1
    End If
End If
End Sub

Private Sub txtdesc_centro_costo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Me.txtdesc_centro_costo.Text = "" Then
        Buscar_CentroCostos 3
    Else
        Buscar_CentroCostos 2
    End If
End If
End Sub

Private Sub txtporcentaje_GotFocus()
Me.txtporcentaje.SelStart = 0
Me.txtporcentaje.SelLength = Len(Me.txtporcentaje.Text)
End Sub

Private Sub txtporcentaje_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtporcentaje, KeyAscii, True, 2, 3
End Sub
