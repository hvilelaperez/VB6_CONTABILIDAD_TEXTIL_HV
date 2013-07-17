VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmMantAspectoAnual 
   Caption         =   "Mantenimiento Aspecto Anual"
   ClientHeight    =   6615
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10770
   LinkTopic       =   "Form1"
   ScaleHeight     =   6615
   ScaleWidth      =   10770
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      Height          =   1935
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   10455
      Begin VB.TextBox txtAno 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2040
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   15
         Top             =   360
         Width           =   1005
      End
      Begin VB.CommandButton btnBuscar 
         Caption         =   "Buscar"
         Height          =   375
         Left            =   8520
         TabIndex        =   14
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox txtCodigo 
         Height          =   285
         Left            =   2040
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   10
         Top             =   1080
         Width           =   1005
      End
      Begin VB.TextBox txtAspecto 
         Height          =   285
         Left            =   3240
         TabIndex        =   9
         Top             =   1080
         Width           =   4365
      End
      Begin VB.TextBox txtCuentaDes 
         Height          =   285
         Left            =   3240
         TabIndex        =   7
         Top             =   1440
         Width           =   4350
      End
      Begin VB.TextBox txtArea 
         Height          =   285
         Left            =   2040
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   6
         Top             =   720
         Width           =   1005
      End
      Begin VB.TextBox txtAreaDes 
         Height          =   285
         Left            =   3240
         TabIndex        =   5
         Top             =   720
         Width           =   4365
      End
      Begin VB.TextBox txtCuenta 
         Height          =   285
         Left            =   2040
         TabIndex        =   8
         Top             =   1440
         Width           =   1005
      End
      Begin VB.Label Label1 
         Caption         =   "Año :"
         Height          =   225
         Left            =   720
         TabIndex        =   16
         Top             =   360
         Width           =   720
      End
      Begin VB.Label Label2 
         Caption         =   "Aspecto : "
         Height          =   255
         Left            =   720
         TabIndex        =   13
         Top             =   1080
         Width           =   1275
      End
      Begin VB.Label Label3 
         Caption         =   "Cuenta :"
         Height          =   255
         Left            =   720
         TabIndex        =   12
         Top             =   1440
         Width           =   735
      End
      Begin VB.Label Label5 
         Caption         =   "Area : "
         Height          =   255
         Left            =   720
         TabIndex        =   11
         Top             =   720
         Width           =   1275
      End
   End
   Begin VB.Frame Frame2 
      Height          =   855
      Left            =   2400
      TabIndex        =   1
      Top             =   5640
      Width           =   5895
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   480
         TabIndex        =   2
         Top             =   240
         Width           =   4995
         _ExtentX        =   8811
         _ExtentY        =   900
         Custom          =   $"FrmMantAspectoAnual.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin VB.Frame Frame1 
      Height          =   3255
      Left            =   0
      TabIndex        =   0
      Top             =   2280
      Width           =   10695
      Begin GridEX20.GridEX GridReg 
         Height          =   2985
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Width           =   10410
         _ExtentX        =   18362
         _ExtentY        =   5265
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         Options         =   8
         RecordsetType   =   1
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "FrmMantAspectoAnual.frx":012C
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   4
         Column(1)       =   "FrmMantAspectoAnual.frx":047E
         Column(2)       =   "FrmMantAspectoAnual.frx":0546
         Column(3)       =   "FrmMantAspectoAnual.frx":05EA
         Column(4)       =   "FrmMantAspectoAnual.frx":068E
         FormatStylesCount=   8
         FormatStyle(1)  =   "FrmMantAspectoAnual.frx":076A
         FormatStyle(2)  =   "FrmMantAspectoAnual.frx":08A2
         FormatStyle(3)  =   "FrmMantAspectoAnual.frx":0952
         FormatStyle(4)  =   "FrmMantAspectoAnual.frx":0A06
         FormatStyle(5)  =   "FrmMantAspectoAnual.frx":0ADE
         FormatStyle(6)  =   "FrmMantAspectoAnual.frx":0B96
         FormatStyle(7)  =   "FrmMantAspectoAnual.frx":0C76
         FormatStyle(8)  =   "FrmMantAspectoAnual.frx":112E
         ImageCount      =   1
         ImagePicture(1) =   "FrmMantAspectoAnual.frx":157A
         PrinterProperties=   "FrmMantAspectoAnual.frx":18CC
      End
   End
End
Attribute VB_Name = "FrmMantAspectoAnual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSql As String
Public i As Integer
Public anio As String
Public opcion As String
Public codigo As String
Public descripcion As String


Sub busquedaEspecifica()
Dim subcadena As String
Dim cadena As String

subcadena = ""

If txtArea.Text <> "" Then
subcadena = subcadena & " and  A.Cod_Area_Costos like '" & Trim(txtArea.Text) & "%' "
End If


If txtCodigo.Text <> "" Then
subcadena = subcadena & " and A.aspecto like '" & Trim(txtCodigo.Text) & "%' "
End If


If txtCuenta.Text <> "" Then
subcadena = subcadena & " and A.Cod_Ctacont like '" & Trim(txtCuenta.Text) & "%' "
End If


subcadena = subcadena & " ORDER BY A.Ano desc "


cadena = " SELECT A.Ano, A.ASPECTO, B.Descripcion AS [Nom Aspecto], A.Cod_Ctacont, C.Des_ctaCont ,A.Porcentaje, A.Cod_Area_Costos, D.Descripcion AS [Nom Area]  FROM dbo.Cn_Aspectos_Costos_Anual A, dbo.Cn_Aspectos_Costos B, dbo.CN_PlanContable C, Costos_Areas d WHERE A.ASPECTO = B.ASPECTO AND A.cod_ctacont = C.cod_ctacont AND a.ano = c.ano AND  A.cod_Area_Costos = D.cod_Area_Costos "

cadena = cadena & subcadena

On Error GoTo ErrCargaGrid
    strSql = cadena
    Set GridReg.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
    
    
    GridReg.Columns("Ano").Width = 1000
    GridReg.Columns("Ano").Caption = "Año"
    
    GridReg.Columns("Aspecto").Width = 1500
    GridReg.Columns("Aspecto").Visible = False
    
    GridReg.Columns("Nom Aspecto").Width = 4000
    
    GridReg.Columns("cod_ctacont").Width = 1500
    GridReg.Columns("cod_ctacont").Caption = "Cuenta"
    
    GridReg.Columns("Des_ctaCont").Width = 4000
    GridReg.Columns("Des_ctaCont").Caption = "Nombre Cuenta"
    
    GridReg.Columns("Nom Area").Width = 3500
    GridReg.Columns("Nom Area").Caption = "Nombre Area"
    
    GridReg.Columns("Cod_Area_Costos").Width = 1500
    GridReg.Columns("Cod_Area_Costos").Visible = False
    
    GridReg.Columns("Porcentaje").Width = 1000
    
    GridReg.AllowEdit = False
Exit Sub
ErrCargaGrid:
ErrorHandler err, "Carga_Grid"
End Sub


Private Sub btnBuscar_Click()
busquedaEspecifica

End Sub

Private Sub Form_Load()
Me.FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
CARGA_GRID
End Sub

Sub CARGA_GRID()
On Error GoTo ErrCargaGrid
    strSql = "EXEC cn_up_man_aspectos_costos_anual 'V','','',0,'',''"
    Set GridReg.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
    
    
    GridReg.Columns("Ano").Width = 1000
    GridReg.Columns("Ano").Caption = "Año"
    
    GridReg.Columns("Aspecto").Width = 1500
    GridReg.Columns("Aspecto").Visible = False
    
    GridReg.Columns("Nom Aspecto").Width = 4000
    
    GridReg.Columns("cod_ctacont").Width = 1500
    GridReg.Columns("cod_ctacont").Caption = "Cuenta"
    
    GridReg.Columns("Des_ctaCont").Width = 4000
    GridReg.Columns("Des_ctaCont").Caption = "Nombre Cuenta"
    
    GridReg.Columns("Nom Area").Width = 3500
    GridReg.Columns("Nom Area").Caption = "Nombre Area"
    
    GridReg.Columns("Cod_Area_Costos").Width = 1500
    GridReg.Columns("Cod_Area_Costos").Visible = False
    
    GridReg.Columns("Porcentaje").Width = 1000
    
    GridReg.AllowEdit = False
Exit Sub
ErrCargaGrid:
ErrorHandler err, "Carga_Grid"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
    With FrmAdicionarAspectoAnual
         .opcion = "adicionar"
         .txtAno.Text = anio
         .CargarDatos
    End With
    FrmAdicionarAspectoAnual.Show 1
    busquedaEspecifica
    GridReg.RowSelected(1) = True
    
Case "MODIFICAR"
    With FrmAdicionarAspectoAnual
         .opcion = "modificar"
         .txtCodigo.Text = GridReg.Value(GridReg.Columns("Aspecto").Index)
         .txtCuenta.Text = GridReg.Value(GridReg.Columns("cod_ctacont").Index)
         .txtPorcentaje.Text = GridReg.Value(GridReg.Columns("porcentaje").Index)
         .txtAno.Text = GridReg.Value(GridReg.Columns("ano").Index)
         .txtArea.Text = GridReg.Value(GridReg.Columns("Cod_Area_Costos").Index)
         .CargarDatos
    End With
    FrmAdicionarAspectoAnual.Show 1
    busquedaEspecifica
    GridReg.RowSelected(i) = True
Case "ELIMINAR"
Dim valor As String
valor = MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Mensaje")
If valor = vbYes Then
   eliminar
   busquedaEspecifica
   GridReg.RowSelected(i) = True
End If
Case "SALIR"
    Unload Me
End Select
End Sub

Sub eliminar()
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSql As String
    Dim proc As String
    Screen.MousePointer = vbHourglass
    
     
    strSql = "EXEC cn_up_man_aspectos_costos_anual 'D','" & GridReg.Value(GridReg.Columns("Aspecto").Index) & "','" & GridReg.Value(GridReg.Columns("cod_ctacont").Index) & "',0,'" & GridReg.Value(GridReg.Columns("ano").Index) & "','" & GridReg.Value(GridReg.Columns("Cod_Area_Costos").Index) & "'"
    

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

Private Sub txtArea_GotFocus()
SelectionText txtArea
End Sub

Private Sub txtArea_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn And txtArea <> "" Then
        If RTrim(txtArea.Text) = "" Then
            BUSCA_AREA_0 3
        Else
            BUSCA_AREA_0 1
        End If
        txtCodigo.SetFocus
    End If
 If KeyAscii = vbKeyReturn And txtArea = "" Then
        BUSCA_AREA_0 4
        txtCodigo.SetFocus
 End If
End Sub


Private Sub txtAreaDes_GotFocus()
SelectionText txtAreaDes
End Sub

Private Sub txtAreaDes_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        BUSCA_AREA_0 3
        txtCodigo.SetFocus
    End If
End Sub

Private Sub txtAspecto_GotFocus()
SelectionText txtAspecto
End Sub

Private Sub txtAspecto_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        BUSCA_ASPECTO_0 3
        txtCuenta.SetFocus
    End If
End Sub

Private Sub txtCodigo_GotFocus()
SelectionText txtCodigo
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
 If KeyAscii = vbKeyReturn And txtCodigo <> "" Then
        If RTrim(txtCodigo.Text) = "" Then
            BUSCA_ASPECTO_0 3
        Else
            BUSCA_ASPECTO_0 1
        End If
        txtCuenta.SetFocus
    End If

 If KeyAscii = vbKeyReturn And txtCodigo = "" Then
        BUSCA_ASPECTO_0 4
        txtCuenta.SetFocus
 End If
End Sub

Private Sub txtCuenta_GotFocus()
SelectionText txtCuenta
End Sub


Private Sub txtCuenta_KeyPress(KeyAscii As Integer)
 If KeyAscii = vbKeyReturn And txtCuenta <> "" Then
        If RTrim(txtCuenta.Text) = "" Then
            BUSCA_CUENTACONTABLE_0 3
        Else
            BUSCA_CUENTACONTABLE_0 1
        End If
        btnBuscar.SetFocus
    End If
If KeyAscii = vbKeyReturn And txtCuenta = "" Then
         BUSCA_CUENTACONTABLE_0 4
         btnBuscar.SetFocus
End If
End Sub


Private Sub txtCuentaDes_GotFocus()
SelectionText txtCuentaDes
End Sub

Private Sub txtCuentaDes_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        BUSCA_CUENTACONTABLE_0 3
        btnBuscar.SetFocus
    End If
End Sub


Private Sub BUSCA_AREA_0(tipo As Integer)
On Error GoTo errx
Dim strSql  As String

    Select Case tipo
    Case 1:
        strSql = "SELECT Cod_Area_Costos as 'Código', Descripcion as 'Descripción' " & _
                 "FROM Costos_Areas WHERE Cod_Area_Costos  like '" & Trim(txtArea.Text) & "%' ORDER BY Cod_Area_Costos "
                
    Case 2, 3:
            strSql = "SELECT Cod_Area_Costos AS 'Código', " & _
            " Descripcion as 'Descripción' " & _
            "FROM Costos_Areas  " & _
            "WHERE Descripcion LIKE '%" & Trim(Me.txtAreaDes.Text) _
            & "%' ORDER BY 2"
            
    Case 4:
             strSql = "SELECT Cod_Area_Costos as 'Código', Descripcion as 'Descripción' FROM dbo.Costos_Areas ORDER BY 2"
    End Select
    
    With frmBusqGeneral3
        .Caption = "Buscar Area"
        .sQuery = strSql
        .CARGAR_DATOS
        Set .oParent = Me
        
        .gexLista.Columns("Código").Caption = "Código"
        .gexLista.Columns("Descripción").Caption = "Descripcion"
        
        .gexLista.Columns("Descripción").Width = 4800
                
        If .gexLista.RowCount > 1 Then
            .Show vbModal
        Else
            codigo = .gexLista.Value(.gexLista.Columns("Código").Index)
            descripcion = .gexLista.Value(.gexLista.Columns("Descripción").Index)
        End If
            
        
        If .gexLista.RowCount > 0 And Not .bCancel Then
            txtArea = codigo
            txtAreaDes = descripcion
            codigo = "": descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    
errx:
    errores err.Number
End Sub


Private Sub BUSCA_ASPECTO_0(tipo As Integer)
On Error GoTo errx
Dim strSql  As String

    Select Case tipo
    Case 1:
        strSql = "SELECT Aspecto as 'Código', Descripcion as 'Descripción' " & _
                 "FROM Cn_Aspectos_Costos WHERE Aspecto  like '" & Trim(txtCodigo.Text) & "%' ORDER BY Aspecto "
                
    Case 2, 3:
            strSql = "SELECT Aspecto AS 'Código', " & _
            " Descripcion as 'Descripción' " & _
            "FROM Cn_Aspectos_Costos  " & _
            "WHERE Descripcion LIKE '%" & Trim(Me.txtAspecto.Text) _
            & "%' ORDER BY 2"
            
    Case 4:
             strSql = "SELECT Aspecto as 'Código', Descripcion as 'Descripción' FROM dbo.Cn_Aspectos_Costos ORDER BY 2"
    End Select
    
    With frmBusqGeneral3
        .Caption = "Buscar Aspecto"
        .sQuery = strSql
        .CARGAR_DATOS
        Set .oParent = Me
        
        .gexLista.Columns("Código").Caption = "Código"
        .gexLista.Columns("Descripción").Caption = "Descripcion"
        
        .gexLista.Columns("Descripción").Width = 4800
                
        If .gexLista.RowCount > 1 Then
            .Show vbModal
        Else
            codigo = .gexLista.Value(.gexLista.Columns("Código").Index)
            descripcion = .gexLista.Value(.gexLista.Columns("Descripción").Index)
        End If
            
        
        If .gexLista.RowCount > 0 And Not .bCancel Then
            txtCodigo = codigo
            txtAspecto = descripcion
            codigo = "": descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    
errx:
    errores err.Number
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
    Case 4:
             strSql = "SELECT Cod_CtaCont as Código, Des_CtaCont as Descripción FROM dbo.CN_PlanContable WHERE Ano='" & txtAno.Text & "' ORDER BY 2"
             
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


