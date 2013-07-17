VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmMantAspecto 
   Caption         =   "Mantenimiento Aspectos"
   ClientHeight    =   4695
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6450
   LinkTopic       =   "Form1"
   ScaleHeight     =   4695
   ScaleWidth      =   6450
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   1095
      Left            =   360
      TabIndex        =   0
      Top             =   3480
      Width           =   5895
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   360
         TabIndex        =   1
         Top             =   360
         Width           =   4995
         _ExtentX        =   8811
         _ExtentY        =   900
         Custom          =   $"FrmMantAspecto.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin GridEX20.GridEX GridReg 
      Height          =   3345
      Left            =   360
      TabIndex        =   2
      Top             =   120
      Width           =   5850
      _ExtentX        =   10319
      _ExtentY        =   5900
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmMantAspecto.frx":012C
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "FrmMantAspecto.frx":047E
      Column(2)       =   "FrmMantAspecto.frx":0546
      Column(3)       =   "FrmMantAspecto.frx":05EA
      Column(4)       =   "FrmMantAspecto.frx":068E
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmMantAspecto.frx":076A
      FormatStyle(2)  =   "FrmMantAspecto.frx":08A2
      FormatStyle(3)  =   "FrmMantAspecto.frx":0952
      FormatStyle(4)  =   "FrmMantAspecto.frx":0A06
      FormatStyle(5)  =   "FrmMantAspecto.frx":0ADE
      FormatStyle(6)  =   "FrmMantAspecto.frx":0B96
      FormatStyle(7)  =   "FrmMantAspecto.frx":0C76
      FormatStyle(8)  =   "FrmMantAspecto.frx":112E
      ImageCount      =   1
      ImagePicture(1) =   "FrmMantAspecto.frx":157A
      PrinterProperties=   "FrmMantAspecto.frx":18CC
   End
End
Attribute VB_Name = "FrmMantAspecto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSql As String
Public i As Integer

Sub CARGA_GRID()
On Error GoTo ErrCargaGrid
    strSql = "EXEC cn_up_man_aspectos_costos 'V','',''"
    Set GridReg.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
    
    GridReg.Columns("Aspecto").Width = 1000
    GridReg.Columns("Descripcion").Width = 4000
    
    
Exit Sub
ErrCargaGrid:
ErrorHandler err, "Carga_Grid"
End Sub


Private Sub Form_Load()
    Me.FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
    With FrmAdicionarAspecto
         .opcion = "adicionar"
    End With
    FrmAdicionarAspecto.Show 1
    CARGA_GRID
    GridReg.RowSelected(1) = True
    
Case "MODIFICAR"
    With FrmAdicionarAspecto
         .opcion = "modificar"
         .txtCodigo.Text = GridReg.Value(GridReg.Columns("Aspecto").Index)
         .txtAspecto.Text = GridReg.Value(GridReg.Columns("Descripcion").Index)
    End With
    FrmAdicionarAspecto.Show 1
    CARGA_GRID
    GridReg.RowSelected(i) = True
Case "ELIMINAR"
Dim valor As String
valor = MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Mensaje")
If valor = vbYes Then
   Eliminar
   CARGA_GRID
   GridReg.RowSelected(i) = True
End If
Case "SALIR"
    Unload Me
End Select
End Sub

Sub Eliminar()
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSql As String
    Dim proc As String
    Screen.MousePointer = vbHourglass
    
     
    strSql = "EXEC cn_up_man_aspectos_costos 'D','" & GridReg.Value(GridReg.Columns("Aspecto").Index) & "',''"
    ExecuteSQL cCONNECT, strSql

    
    Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
  Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler err, "Salvar_Datos"
End Sub


Private Sub GridReg_Click()
    i = GridReg.Row
End Sub
