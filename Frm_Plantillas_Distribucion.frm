VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_Plantillas_Distribucion 
   Caption         =   "Plantillas Distribucion Centros Costos"
   ClientHeight    =   5010
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6750
   LinkTopic       =   "Form1"
   ScaleHeight     =   5010
   ScaleWidth      =   6750
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   5400
      TabIndex        =   9
      Top             =   240
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   900
      Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   1695
      Left            =   840
      TabIndex        =   4
      Top             =   2280
      Width           =   5175
      Begin VB.CommandButton cmdcancelar 
         Caption         =   "&Cancelar"
         Height          =   375
         Left            =   2655
         TabIndex        =   8
         Top             =   1200
         Width           =   1335
      End
      Begin VB.CommandButton cmdaceptar 
         Caption         =   "&Aceptar"
         Height          =   375
         Left            =   1215
         TabIndex        =   7
         Top             =   1200
         Width           =   1335
      End
      Begin VB.TextBox txtdescripcion 
         Height          =   315
         Left            =   360
         MaxLength       =   50
         TabIndex        =   6
         Top             =   600
         Width           =   4575
      End
      Begin VB.Label Label2 
         Caption         =   "Descripción:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   240
         Width           =   1455
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   240
      TabIndex        =   3
      Top             =   4320
      Width           =   6255
      _ExtentX        =   11033
      _ExtentY        =   900
      Custom          =   $"Frm_Plantillas_Distribucion.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3135
      Left            =   120
      TabIndex        =   2
      Top             =   960
      Width           =   6495
      _ExtentX        =   11456
      _ExtentY        =   5530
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
      Column(1)       =   "Frm_Plantillas_Distribucion.frx":0180
      Column(2)       =   "Frm_Plantillas_Distribucion.frx":0248
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_Plantillas_Distribucion.frx":02EC
      FormatStyle(2)  =   "Frm_Plantillas_Distribucion.frx":0424
      FormatStyle(3)  =   "Frm_Plantillas_Distribucion.frx":04D4
      FormatStyle(4)  =   "Frm_Plantillas_Distribucion.frx":0588
      FormatStyle(5)  =   "Frm_Plantillas_Distribucion.frx":0660
      FormatStyle(6)  =   "Frm_Plantillas_Distribucion.frx":0718
      ImageCount      =   0
      PrinterProperties=   "Frm_Plantillas_Distribucion.frx":07F8
   End
   Begin VB.TextBox txtplantilla 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   2520
      TabIndex        =   1
      Top             =   270
      Width           =   2055
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   6120
      Top             =   120
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label1 
      Caption         =   "Nro de Plantilla:"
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
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   2175
   End
End
Attribute VB_Name = "Frm_Plantillas_Distribucion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcion As String
Dim SID As String
Private Sub cmdaceptar_Click()
    Call Salvar_Data
    Me.Frame1.Visible = False
    Buscar
    Call GridEX1.Find(GridEX1.Columns("Id_Plantilla_Centros_Costos").Index, jgexEqual, SID)
End Sub

Private Sub cmdcancelar_Click()
    Me.Frame1.Visible = False
End Sub

Private Sub Form_Load()
    Me.Frame1.Visible = False
    Me.FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ADICIONAR"
        Me.Frame1.Visible = True
        Me.txtdescripcion.SetFocus
        Me.txtdescripcion.Text = ""
        Opcion = "A"
    Case "MODIFICAR"
        SID = GridEX1.Value(GridEX1.Columns("Id_Plantilla_Centros_Costos").Index)
        Me.Frame1.Visible = True
        Me.txtdescripcion.SetFocus
        Me.txtdescripcion.Text = Trim(GridEX1.Value(GridEX1.Columns("Descripcion").Index))
        Opcion = "M"
    Case "ELIMINAR"
        If MsgBox("¿Seguro de Eliminar Data?", vbInformation + vbYesNo, "Mensaje del Sistema") = vbYes Then
            Call Eliminar_Data
            Buscar
        Else
            Exit Sub
        End If
    Case "DETALLE"
        If Me.GridEX1.RowCount = 0 Then Exit Sub
        Load Frm_Plantillas_Distribucion_Detalle
        Set Frm_Plantillas_Distribucion_Detalle.oParent = Me
        Frm_Plantillas_Distribucion_Detalle.Id_Plantilla_Centros_Costos = Trim(Me.GridEX1.Value(Me.GridEX1.Columns("Id_Plantilla_Centros_Costos").Index))
        Frm_Plantillas_Distribucion_Detalle.lblplantilla.Caption = Trim(Me.GridEX1.Value(Me.GridEX1.Columns("Descripcion").Index))
        Frm_Plantillas_Distribucion_Detalle.BuscarDetalle
        Frm_Plantillas_Distribucion_Detalle.Show vbModal
        Set Frm_Plantillas_Distribucion_Detalle = Nothing
    Case "SALIR"
        Unload Me
End Select
End Sub

Sub Eliminar_Data()
    On Error GoTo fall
    Dim strSQL As String
    Dim Accion As String
    Accion = "D"
    strSQL = "cn_up_Plantillas_Centros_Costos '$','$','$'"
    strSQL = VBsprintf(strSQL, Accion, Me.GridEX1.Value(Me.GridEX1.Columns("Id_Plantilla_Centros_Costos").Index), "")
    ExecuteCommandSQL cCONNECT, strSQL
    Exit Sub
fall:
    MsgBox err.Description
End Sub

Sub Salvar_Data()
    On Error GoTo fall
    Dim strSQL As String
    Dim Accion As String
    Me.Frame1.Visible = True
    If Opcion = "A" Then
        Accion = "I"
        strSQL = "cn_up_Plantillas_Centros_Costos '$',$,'$'"
        strSQL = VBsprintf(strSQL, Accion, 0, Trim(Me.txtdescripcion.Text))
    ElseIf Opcion = "M" Then
        Accion = "U"
        strSQL = "cn_up_Plantillas_Centros_Costos '$','$','$'"
        strSQL = VBsprintf(strSQL, Accion, Me.GridEX1.Value(Me.GridEX1.Columns("Id_Plantilla_Centros_Costos").Index), Trim(Me.txtdescripcion.Text))
    End If
    ExecuteCommandSQL cCONNECT, strSQL
    Exit Sub
fall:
    MsgBox err.Description
End Sub


Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "BUSCAR"
        Buscar
End Select
End Sub

Private Sub txtdescripcion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Me.cmdaceptar.SetFocus
End If
End Sub

Private Sub txtplantilla_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Buscar
End If
End Sub

Sub Buscar()
    On Error GoTo fall
    Dim strSQL As String
    Dim adors As ADODB.Recordset
    strSQL = "CN_MUESTRA_PLANTILLAS_CENTROS_COSTOS '" & IIf(IsNull(Trim(Me.txtplantilla.Text)), 0, Trim(Me.txtplantilla.Text)) & "'"
    Set adors = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Set Me.GridEX1.ADORecordset = adors
    
    Me.GridEX1.Columns("Id_Plantilla_Centros_Costos").Width = 400
    Me.GridEX1.Columns("Id_Plantilla_Centros_Costos").Caption = "ID"
    Me.GridEX1.Columns("Descripcion").Width = 4050
    Me.GridEX1.Columns("Fec_Creacion").Width = 2000
    Me.GridEX1.Columns("Fec_Creacion").Caption = "Fecha Creacion"
    Exit Sub
fall:
    Set adors = Nothing
End Sub


