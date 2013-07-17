VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmGenAnaliDocumDiv 
   Caption         =   "Generar Analíticas Docum. Diversos"
   ClientHeight    =   9555
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13020
   LinkTopic       =   "Form1"
   ScaleHeight     =   9555
   ScaleWidth      =   13020
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   5100
      TabIndex        =   29
      Top             =   8910
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmGenAnaliDocumDiv.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Caption         =   "Argumentos de Búsqueda"
      Height          =   2220
      Left            =   30
      TabIndex        =   0
      Top             =   60
      Width           =   12900
      Begin VB.TextBox txtCod_Moneda 
         Height          =   285
         Left            =   3375
         TabIndex        =   18
         Top             =   225
         Width           =   615
      End
      Begin VB.TextBox txtNom_Moneda 
         Height          =   285
         Left            =   4095
         TabIndex        =   17
         Top             =   225
         Width           =   1680
      End
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1305
         MaxLength       =   4
         TabIndex        =   16
         Top             =   240
         Width           =   540
      End
      Begin VB.TextBox txtPeriodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1920
         MaxLength       =   2
         TabIndex        =   15
         Top             =   240
         Width           =   360
      End
      Begin VB.TextBox txtNum_Ruc 
         Height          =   285
         Left            =   1395
         TabIndex        =   14
         Top             =   975
         Width           =   1380
      End
      Begin VB.TextBox txtDes_Anexo 
         Height          =   285
         Left            =   2850
         TabIndex        =   13
         Top             =   975
         Width           =   4245
      End
      Begin VB.TextBox txtCod_Anxo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   8160
         MaxLength       =   4
         TabIndex        =   12
         Top             =   990
         Width           =   750
      End
      Begin VB.TextBox txtCod_TipAnex 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   7785
         MaxLength       =   1
         TabIndex        =   11
         Top             =   990
         Width           =   315
      End
      Begin VB.TextBox txtNum_Docum 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   7800
         MaxLength       =   15
         TabIndex        =   10
         Top             =   1605
         Width           =   1440
      End
      Begin VB.TextBox txtSer_Docum 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   6570
         MaxLength       =   3
         TabIndex        =   9
         Top             =   1635
         Width           =   540
      End
      Begin VB.TextBox txtCod_TipDoc 
         BackColor       =   &H80000014&
         Height          =   300
         Left            =   3540
         MaxLength       =   2
         TabIndex        =   8
         Text            =   "FA"
         Top             =   1620
         Width           =   360
      End
      Begin VB.TextBox txtDes_TipDoc 
         BackColor       =   &H80000014&
         Height          =   300
         Left            =   3900
         MaxLength       =   30
         TabIndex        =   7
         Top             =   1620
         Width           =   1950
      End
      Begin VB.OptionButton opPendiente 
         Caption         =   "Pendientes"
         Height          =   255
         Left            =   180
         TabIndex        =   6
         Top             =   1320
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.OptionButton opCanceladas 
         Caption         =   "Canceladas"
         Height          =   255
         Left            =   1380
         TabIndex        =   5
         Top             =   1320
         Width           =   1215
      End
      Begin VB.OptionButton opTodas 
         Caption         =   "Todas"
         Height          =   255
         Left            =   2580
         TabIndex        =   4
         Top             =   1320
         Width           =   855
      End
      Begin VB.OptionButton optDocumEspecifico 
         Caption         =   "Documento Específico"
         Height          =   255
         Left            =   180
         TabIndex        =   3
         Top             =   1650
         Width           =   2010
      End
      Begin VB.TextBox txtCuenta 
         Height          =   285
         Left            =   1680
         TabIndex        =   2
         Top             =   570
         Width           =   1230
      End
      Begin VB.TextBox txtDes_Cuenta 
         Height          =   285
         Left            =   2940
         TabIndex        =   1
         Top             =   570
         Width           =   6375
      End
      Begin FunctionsButtons.FunctButt funcBuscar 
         Height          =   480
         Left            =   9420
         TabIndex        =   19
         Top             =   525
         Width           =   1065
         _ExtentX        =   1852
         _ExtentY        =   847
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~4~~0~Verdadero~Falso~&Buscar~"
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1000
         ControlHeigth   =   450
         ControlSeparator=   80
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Moneda"
         Height          =   195
         Left            =   2670
         TabIndex        =   27
         Top             =   255
         Width           =   585
      End
      Begin VB.Label Label1 
         Caption         =   "Año / Período:"
         Height          =   210
         Left            =   120
         TabIndex        =   26
         Tag             =   "Document Type"
         Top             =   270
         Width           =   1230
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Análisis"
         Height          =   195
         Left            =   210
         TabIndex        =   25
         Top             =   1020
         Width           =   525
      End
      Begin VB.Label Label3 
         Caption         =   "Anexo:"
         Height          =   210
         Left            =   7185
         TabIndex        =   24
         Tag             =   "Document Type"
         Top             =   1020
         Width           =   555
      End
      Begin VB.Label lblCod_TipOrdCom 
         Caption         =   "Tipo Documento:"
         Height          =   195
         Left            =   2250
         TabIndex        =   23
         Tag             =   "Document Type"
         Top             =   1680
         Width           =   1230
      End
      Begin VB.Label Label4 
         Caption         =   "Serie Docum.:"
         Height          =   360
         Left            =   5925
         TabIndex        =   22
         Top             =   1575
         Width           =   675
      End
      Begin VB.Label Label6 
         Caption         =   "Número :"
         Height          =   225
         Left            =   7155
         TabIndex        =   21
         Tag             =   "Number"
         Top             =   1695
         Width           =   645
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta (Obligatorio)"
         Height          =   195
         Left            =   180
         TabIndex        =   20
         Top             =   630
         Width           =   1395
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6525
      Left            =   30
      TabIndex        =   28
      Top             =   2310
      Width           =   12915
      _ExtentX        =   22781
      _ExtentY        =   11509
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
      ImagePicture1   =   "frmGenAnaliDocumDiv.frx":0090
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmGenAnaliDocumDiv.frx":03E2
      Column(2)       =   "frmGenAnaliDocumDiv.frx":04AA
      Column(3)       =   "frmGenAnaliDocumDiv.frx":054E
      Column(4)       =   "frmGenAnaliDocumDiv.frx":05F2
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmGenAnaliDocumDiv.frx":06CE
      FormatStyle(2)  =   "frmGenAnaliDocumDiv.frx":0806
      FormatStyle(3)  =   "frmGenAnaliDocumDiv.frx":08B6
      FormatStyle(4)  =   "frmGenAnaliDocumDiv.frx":096A
      FormatStyle(5)  =   "frmGenAnaliDocumDiv.frx":0A42
      FormatStyle(6)  =   "frmGenAnaliDocumDiv.frx":0AFA
      FormatStyle(7)  =   "frmGenAnaliDocumDiv.frx":0BDA
      FormatStyle(8)  =   "frmGenAnaliDocumDiv.frx":1092
      ImageCount      =   1
      ImagePicture(1) =   "frmGenAnaliDocumDiv.frx":14DE
      PrinterProperties=   "frmGenAnaliDocumDiv.frx":1830
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   8850
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmGenAnaliDocumDiv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim strSQL As String
Dim sSQL As String
Dim sPendCancelTodas As String
Dim sCod_Tipo_Ori_tempo  As String
Dim sNum_corre_Tempo As String

Private Sub Form_Load()
    txtAno = sAnoContableVigente
    txtPeriodo = sPeriodoContableVigente
    
    txtCod_Moneda.Text = "SOL"
    txtCod_TipAnex.Text = "P"
    
    'FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
    
End Sub

Private Sub funcBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Buscar
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Call Reporte
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub TxtAno_GotFocus()
SelectionText txtAno
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub txtPeriodo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtCod_Moneda.SetFocus
    End If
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
                txtNum_Ruc.SetFocus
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
                    txtNum_Ruc.SetFocus
                End If
                Codigo = "": Descripcion = ""
                Set oTipo = Nothing
                Set Rs = Nothing
    End Select
End Sub


Private Sub txtNum_Ruc_GotFocus()
    SelectionText txtNum_Ruc
End Sub




Private Sub SeteaGrid1()
Dim oGroup As GridEX20.JSGroup
Dim oFormat As JSFormatStyle

Set oGroup = GridEX1.Groups.Add(GridEX1.Columns("DES_ANEXO").Index, jgexSortAscending)
Set oGroup = GridEX1.Groups.Add(GridEX1.Columns("DOCUMENTO").Index, jgexSortAscending)

If txtCod_TipAnex = "" Then
    GridEX1.DefaultGroupMode = jgexDGMCollapsed
Else
    GridEX1.DefaultGroupMode = jgexDGMCollapsed
End If
GridEX1.BackColorRowGroup = &H80000005

GridEX1.Columns("Des_Anexo").Visible = False
GridEX1.Columns("Cod_TipDoc").Visible = False
GridEX1.Columns("Ser_Docum").Visible = False
GridEX1.Columns("Num_Docum").Visible = False
GridEX1.Columns("Documento").Width = 2000
GridEX1.Columns("Cod_TipAnex").Visible = False
GridEX1.Columns("Cod_Anxo").Visible = False
GridEX1.Columns("Anexo").Width = 735
GridEX1.Columns("Num_Ruc").Width = 1380
GridEX1.Columns("Saldo_Inicial").Visible = False '.Width = 1500
GridEX1.Columns("Imp_Debe").Visible = False  '.Width = 1500
GridEX1.Columns("Imp_Haber").Visible = False  '.Width = 1500
GridEX1.Columns("Saldo_Final").Visible = False '.Width = 1500
'GridEX1.Columns("Cod_TipoOri").Width = 990
'GridEX1.Columns("Num_Corre").Width = 1500
GridEX1.Columns("Des_Anexo").Caption = "Des_Anexo"
GridEX1.Columns("Cod_TipDoc").Caption = "Cod_TipDoc"
GridEX1.Columns("Ser_Docum").Caption = "Ser_Docum"
GridEX1.Columns("Num_Docum").Caption = "Num_Docum"
GridEX1.Columns("Documento").Caption = "Documento"
GridEX1.Columns("Cod_TipAnex").Caption = "Cod_TipAnex"
GridEX1.Columns("Cod_Anxo").Caption = "Cod_Anxo"
GridEX1.Columns("Anexo").Caption = "Anexo"
GridEX1.Columns("Num_Ruc").Caption = "Num_Ruc"
GridEX1.Columns("Saldo_Inicial").Caption = "Saldo_Inicial"
GridEX1.Columns("Imp_Debe").Caption = "Imp_Debe"
GridEX1.Columns("Imp_Haber").Caption = "Imp_Haber"
GridEX1.Columns("Saldo_Final").Caption = "Saldo_Final"
'GridEX1.Columns("Cod_TipoOri").Caption = "Cod_TipoOri"
'GridEX1.Columns("Num_Corre").Caption = "Num_Corre"

GridEX1.Columns("Fec_EmiDoc").Width = 1050
GridEX1.Columns("Imp_Total").Width = 1305
GridEX1.Columns("Cod_Moneda").Width = 450
GridEX1.Columns("Cod_Ctacont").Width = 1050
GridEX1.Columns("Des_Ctacont").Width = 400
GridEX1.Columns("Periodo").Visible = False
GridEX1.Columns("Saldo_Inicial_Bruto").Visible = False
GridEX1.Columns("Imp_AcumDifCambioDebe").Visible = False
GridEX1.Columns("Imp_AcumDifCambioHaber").Visible = False
GridEX1.Columns("Imp_Debe_Bruto").Visible = False
GridEX1.Columns("Imp_DifCambioDebe").Visible = False
GridEX1.Columns("Imp_Haber_Bruto").Visible = False
GridEX1.Columns("Imp_DifCambioHaber").Visible = False
GridEX1.Columns("Saldo_Final_Bruto").Visible = False

GridEX1.Columns("Fec_EmiDoc").Caption = "F/Emisión"
GridEX1.Columns("Imp_Total").Caption = "Importe. Total"
GridEX1.Columns("Cod_Moneda").Caption = "Mon.Docum"

GridEX1.Columns("Imp_Total").Format = "#,###,###.00"

GridEX1.Columns("Saldo_inicial").Format = "#,###,###.00"
GridEX1.Columns("Imp_debe").Format = "#,###,###.00"
GridEX1.Columns("Imp_haber").Format = "#,###,###.00"
GridEX1.Columns("Saldo_final").Format = "#,###,###.00"

GridEX1.Columns("origen").Width = 400
GridEX1.Columns("Comp").Width = 550
GridEX1.Columns("tipo_cambio").Width = 700
GridEX1.Columns("imp_debe_soles").Width = 1200
GridEX1.Columns("imp_haber_soles").Width = 1200
GridEX1.Columns("imp_debe_dolares").Width = 1200
GridEX1.Columns("imp_haber_dolares").Width = 1200
GridEX1.Columns("imp_otros").Width = 1500

GridEX1.Columns("cod_moneda").ColPosition = 11
GridEX1.Columns("origen").ColPosition = 12
GridEX1.Columns("Comp").ColPosition = 13
GridEX1.Columns("tipo_cambio").ColPosition = 14
GridEX1.Columns("imp_debe_soles").ColPosition = 15
GridEX1.Columns("imp_haber_soles").ColPosition = 16
GridEX1.Columns("imp_debe_dolares").ColPosition = 17
GridEX1.Columns("imp_haber_dolares").ColPosition = 18
GridEX1.Columns("imp_otros").ColPosition = 19

GridEX1.Columns("imp_debe_soles").Format = "#,###,###.00"
GridEX1.Columns("imp_haber_soles").Format = "#,###,###.00"
GridEX1.Columns("imp_debe_dolares").Format = "#,###,###.00"
GridEX1.Columns("imp_haber_dolares").Format = "#,###,###.00"
GridEX1.Columns("imp_otros").Format = "#,###,###.00"

GridEX1.ContinuousScroll = True
End Sub

Private Sub GridEX1_DblClick()
    Dim i As Integer
    For i = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(i).Key & Chr(34) & ").width = " & CStr(GridEX1.Columns(i).Width)
    Next
    
    For i = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(i).Key & Chr(34) & ").CAPTION = " & Chr(34) & CStr(GridEX1.Columns(i).Key) & Chr(34)
    Next
End Sub



Public Sub Buscar()
On Error GoTo dprDepurar

If txtCuenta.Text = "" Then
    Aviso "Debe ingresar cuenta contable", 1
    Exit Sub
End If

If opPendiente Then sPendCancelTodas = "P"
If opCanceladas Then sPendCancelTodas = "C"
If opTodas Then sPendCancelTodas = "T"

If UCase(txtCod_Moneda.Text) = "SOL" Then
    sSQL = "CN_Consulta_CtaCte_Saldo_Diversos_Mensual_Soles   '$','$','$','$','$','$','$','$','$','$'"
    sSQL = VBsprintf(sSQL, txtAno.Text, txtPeriodo.Text, txtCuenta.Text, txtCod_TipAnex.Text, txtCod_Anxo.Text, sPendCancelTodas, txtCod_TipDoc.Text, txtSer_Docum.Text, txtNum_Docum.Text, "1")
End If

'If UCase(txtCod_Moneda.Text) = "USD" Then
'    sSQL = "CN_Consulta_CtaCte_Saldo_Mensual_Dolares '$','$','$','$','$','$','$','$','$','$','$','$'"
'    sSQL = VBsprintf(sSQL, txtAno.Text, txtPeriodo.Text, txtCod_TipoOri.Text, txtCod_TipAnex.Text, txtCod_Anxo.Text, "", sPendCancelTodas, "", "", "", txtCuenta.Text, "1")
'End If

GridEX1.DefaultGroupMode = jgexDGMCollapsed ' jgexDGMExpanded

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)


SeteaGrid1


Exit Sub

dprDepurar:
errores err.Number
  
End Sub


Private Sub txtDes_Anexo_KeyPress(KeyAscii As Integer)
    GridEX1.ClearFields
    If KeyAscii = vbKeyReturn Then
        If Trim(txtDes_Anexo.Text) <> "" Then
            If Len(Trim(txtDes_Anexo)) > 2 Then
                Call Busca_Anexo(2, 1)
            Else
                Aviso "Debe ingresar al menos 3 caracteres del Nombre requerido", 1
                Exit Sub
            End If
        Else
            Aviso "Debe ingresar al menos 3 caracteres del Nombre requerido", 1
            Exit Sub
        End If
    End If
End Sub

Private Sub BUSCARUC(Opcion As Integer)

On Error GoTo Fin
Dim strSQL As String
Dim oTipo As New frmBusqGeneral

    strSQL = "SELECT num_ruc as Ruc,Des_Anexo Descripcion FROM CN_AnexosContables "
    txtNum_Ruc = Trim(txtNum_Ruc)
    
    strSQL = strSQL & " where num_ruc like '%" & txtNum_Ruc & "%' "
    
    txtNum_Ruc = ""
        
    Set oTipo.oParent = Me
    
    oTipo.sQuery = strSQL
    oTipo.Cargar_Datos
    oTipo.DGridLista.Columns(1).Width = 4350.047
    oTipo.Show 1
    If Codigo <> "" Then
      txtNum_Ruc = Trim(Codigo)
      txtDes_Anexo = Trim(Descripcion)
      
      strSQL = "SELECT Cod_TipAnEx FROM CN_AnexosContables WHERE num_ruc = '" & txtNum_Ruc.Text & "' "
      txtCod_TipAnex.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
      strSQL = "SELECT Cod_Anxo FROM CN_AnexosContables WHERE num_ruc = '" & txtNum_Ruc.Text & "' "
      txtCod_Anxo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
      
      SendKeys "{TAB}"
    End If
    Set oTipo = Nothing
    
Exit Sub
Resume
Fin:
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda (" & Opcion & ")"
End Sub


Private Sub txtNum_Ruc_KeyPress(KeyAscii As Integer)
  txtCod_Anxo.Text = ""
  If KeyAscii = 13 Then
    BUSCARUC 1
  End If
End Sub
Private Sub txtCod_TipDoc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then

            Set frmBusqGeneral.oParent = Me
                frmBusqGeneral.sQuery = "SELECT COD_TIPDOC AS CODIGO, DES_TIPDOC AS DESCRIPCION , DOC_SUNAT AS TIPO FROM CN_TIPOSDOCUM WHERE COD_TIPDOC LIKE '%" & Trim(txtCod_TipDoc.Text) & "%'"
                frmBusqGeneral.Cargar_Datos
                frmBusqGeneral.Show 1
            If Codigo <> "" Then
                txtCod_TipDoc.Text = Codigo
                txtDes_TipDoc.Text = Descripcion
                txtSer_Docum.SetFocus
                
            Else
                txtCod_TipDoc.Text = ""
                txtDes_TipDoc.Text = ""
            End If
            Codigo = ""
            Descripcion = ""

    End If
End Sub


Private Sub txtSer_Docum_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtNum_Docum.SetFocus
    End If
End Sub

Private Sub txtNum_Docum_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        funcBuscar.SetFocus
    End If
End Sub


Sub Busca_Anexo(Tipo As Integer, Ubic As Integer)
Dim strSQL As String
Dim iLen As Integer
    Select Case Tipo
        Case 1:
                If Ubic = 1 Then
                    strSQL = "SELECT MIN(DATALENGTH(COD_ANXO)) FROM CN_AnexosContables"
                    iLen = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
                    txtCod_Anxo.Text = Right(Repl("0", iLen) & txtCod_Anxo, iLen)
                    
                     
                     strSQL = "SELECT Des_Anexo FROM CN_AnexosContables WHERE Cod_TipAnEX = '" & txtCod_TipAnex.Text & "' AND Cod_Anxo = '" & txtCod_Anxo.Text & "'"
                     txtDes_Anexo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                     funcBuscar.SetFocus
                     
                     Exit Sub
                     
                Else
                End If
        Case 2:
        
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                If Ubic = 1 Then
                    oTipo.sQuery = "SELECT Cod_Anxo as Código, Des_Anexo as Descripción FROM CN_AnexosContables WHERE Cod_TipAnEX = '" & txtCod_TipAnex.Text & "' AND Des_Anexo like '%" & Trim(txtDes_Anexo.Text) & "%'"
                Else
                End If
                oTipo.Cargar_Datos
                oTipo.Top = txtDes_Anexo.Top + txtDes_Anexo.Height
                oTipo.Left = txtDes_Anexo.Left
                oTipo.DGridLista.Columns(1).Width = 4800
                oTipo.Show 1
                If Codigo <> "" Then
                    If Ubic = 1 Then
                        txtCod_Anxo.Text = Trim(Codigo)
                        txtDes_Anexo.Text = Trim(Descripcion)
                        strSQL = "SELECT num_ruc FROM CN_AnexosContables WHERE Cod_TipAnEX = '" & txtCod_TipAnex.Text & "' AND Cod_Anxo = '" & txtCod_Anxo.Text & "'"
                        txtNum_Ruc = Trim(DevuelveCampo(strSQL, cCONNECT))

                        funcBuscar.SetFocus
                    Else
                    End If
                End If
                Set oTipo = Nothing
                Set Rs = Nothing
                
    End Select
    
End Sub



Private Sub txtCuenta_GotFocus()
    SelectionText txtCuenta
End Sub

Private Sub txtCuenta_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 40 Then
        txtDes_Cuenta.SetFocus
End If
End Sub

Private Sub txtCuenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn And txtCuenta <> "" Then
        If RTrim(txtCuenta.Text) = "" Then
            BUSCA_CUENTACONTABLE 3
        Else
            BUSCA_CUENTACONTABLE 1
        End If
    Else
        If KeyAscii = vbKeyReturn Then
            funcBuscar.SetFocus
        End If
    End If
End Sub


Private Sub BUSCA_CUENTACONTABLE(Tipo As Integer)
On Error GoTo errx
Dim strSQL  As String

    Select Case Tipo
    Case 1:
        strSQL = "SELECT COD_CTACONT as 'Código', DES_CTACONT as 'Descripción' " & _
                 "FROM CN_PLANCONTABLE WHERE ANO = '" & txtAno & "' AND  COD_CTACONT like '" & Trim(txtCuenta.Text) & "%' ORDER BY COD_CTACONT "
                
    Case 2, 3:
            strSQL = "SELECT COD_CTACONT AS 'Código', " & _
            " DES_CTACONT as 'Descripción' " & _
            "FROM CN_PLANCONTABLE " & _
            "WHERE ANO = '" & txtAno & "' AND  DES_CTACONT LIKE '%" & Trim(Me.txtDes_Cuenta.Text) _
            & "%' AND DATALENGTH(RTRIM(COD_CTACONT)) = 8 ORDER BY 2"
    End Select
    
    With frmBusqGeneral3
        .Caption = "Buscar Cuenta"
        .sQuery = strSQL
        .Cargar_Datos
        Set .oParent = Me
        
        .gexLista.Columns("Código").Caption = "Código"
        .gexLista.Columns("Descripción").Caption = "Desc. Cuenta"
        
        .gexLista.Columns("Descripción").Width = 4800
                
        If .gexLista.RowCount > 1 Then
            .Show vbModal
        Else
            Codigo = .gexLista.Value(.gexLista.Columns("Código").Index)
            Descripcion = .gexLista.Value(.gexLista.Columns("Descripción").Index)
        End If
            
        
        If .gexLista.RowCount > 0 And Not .bCancel Then
            txtCuenta = Codigo
            txtDes_Cuenta = Descripcion
            funcBuscar.SetFocus
            Codigo = "": Descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    
errx:
    errores err.Number
End Sub


Private Sub Reporte()
Dim oo As Object
Dim Ruta As String
On Error GoTo errReporte

If opPendiente Then sPendCancelTodas = "P"
If opCanceladas Then sPendCancelTodas = "C"
If opTodas Then sPendCancelTodas = "T"

If UCase(txtCod_Moneda.Text) = "SOL" Then
    sSQL = "CN_Consulta_CtaCte_Saldo_Diversos_Mensual_Soles   '$','$','$','$','$','$','$','$','$','$'"
    sSQL = VBsprintf(sSQL, txtAno.Text, txtPeriodo.Text, txtCuenta.Text, txtCod_TipAnex.Text, txtCod_Anxo.Text, sPendCancelTodas, txtCod_TipDoc.Text, txtSer_Docum.Text, txtNum_Docum.Text, "1")
End If

'If UCase(txtCod_Moneda.Text) = "USD" Then
'    strSQL = "CN_Consulta_CtaCte_Saldo_Mensual_Dolares '$','$','$','$','$','$','$','$','$','$','$','$'"
'    strSQL = VBsprintf(strSQL, txtAno.Text, txtPeriodo.Text, txtCod_TipoOri.Text, txtCod_TipAnex.Text, txtCod_Anxo.Text, "", sPendCancelTodas, "", "", "", txtCuenta.Text, "2")
'End If

Ruta = vRuta & "\RptCtaCteClientes_Diversos.xlt"
Set oo = CreateObject("excel.application")
oo.workbooks.Open Ruta
oo.Visible = False
oo.DisplayAlerts = False
oo.run "Reporte", sSQL, cCONNECT, DevuelveCampo("select nom_periodo from cn_periodos where periodo='" & Trim(txtPeriodo.Text) & "'", cCONNECT) & Space(1) & Trim(txtAno.Text)
oo.Visible = True
Set oo = Nothing

Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Voucher Finanzas"
End Sub






Private Sub GridEX1_RowFormat(RowBuffer As GridEX20.JSRowData)
Dim strGroupCaption As String

    If RowBuffer.RowType = jgexRowTypeGroupHeader Then
        strGroupCaption = RTrim(RowBuffer.GroupCaption)
        
        If RowBuffer.GroupLevel = 2 Then
            strGroupCaption = strGroupCaption & "    SOLES [ S.Inicial: " & RowBuffer.GetSubTotal(GridEX1.Columns("Saldo_Inicial").Index, jgexMin)
            strGroupCaption = strGroupCaption & " Debe : " & RowBuffer.GetSubTotal(GridEX1.Columns("Imp_Debe").Index, jgexMin)
            strGroupCaption = strGroupCaption & " Haber: " & RowBuffer.GetSubTotal(GridEX1.Columns("Imp_Haber").Index, jgexMin)
            strGroupCaption = strGroupCaption & " S.Final: " & RowBuffer.GetSubTotal(GridEX1.Columns("Saldo_Final").Index, jgexMin) & " ]  "
            
            strGroupCaption = strGroupCaption & " DOLARES [ S.Inicial: " & RowBuffer.GetSubTotal(GridEX1.Columns("Dol_Saldo_Inicial").Index, jgexMin)
            strGroupCaption = strGroupCaption & " Debe : " & RowBuffer.GetSubTotal(GridEX1.Columns("Dol_Imp_Debe").Index, jgexMin)
            strGroupCaption = strGroupCaption & " Haber: " & RowBuffer.GetSubTotal(GridEX1.Columns("Dol_Imp_Haber").Index, jgexMin)
            strGroupCaption = strGroupCaption & " S.Final: " & RowBuffer.GetSubTotal(GridEX1.Columns("Dol_Saldo_Final").Index, jgexMin) & " ] "
            
        End If
        
        RowBuffer.GroupCaption = strGroupCaption
        
    End If
End Sub



