VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmLetra 
   Caption         =   "Form1"
   ClientHeight    =   8985
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   13860
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8985
   ScaleWidth      =   13860
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Busqueda Proveedores"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   1275
      Left            =   195
      TabIndex        =   9
      Top             =   60
      Width           =   13515
      Begin VB.TextBox TxtDes_Anxo 
         Height          =   315
         Left            =   4665
         TabIndex        =   22
         Top             =   285
         Width           =   4695
      End
      Begin VB.TextBox TxtCod_Anxo 
         Height          =   315
         Left            =   3855
         TabIndex        =   21
         Top             =   285
         Width           =   795
      End
      Begin VB.TextBox TxtCod_TipoAnxo 
         Height          =   315
         Left            =   3315
         MaxLength       =   1
         TabIndex        =   19
         Text            =   "P"
         Top             =   285
         Width           =   375
      End
      Begin VB.TextBox txtRuc 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1935
         MaxLength       =   11
         TabIndex        =   1
         Top             =   300
         Width           =   1200
      End
      Begin VB.OptionButton optProv 
         Caption         =   "Proveedor"
         Height          =   255
         Left            =   195
         TabIndex        =   18
         Top             =   330
         Value           =   -1  'True
         Width           =   1065
      End
      Begin VB.OptionButton optCod_Grupo 
         Caption         =   "Cod_Grupo"
         Height          =   270
         Left            =   6240
         TabIndex        =   17
         Top             =   727
         Width           =   1125
      End
      Begin VB.TextBox txtNroLetraProveedor 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   10980
         MaxLength       =   12
         TabIndex        =   16
         Top             =   300
         Width           =   960
      End
      Begin VB.TextBox txtNumPropio 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   4830
         MaxLength       =   6
         TabIndex        =   15
         Top             =   720
         Width           =   1200
      End
      Begin VB.OptionButton optNroPropio 
         Caption         =   "Nro Letra Propio"
         Height          =   270
         Left            =   3120
         TabIndex        =   14
         Top             =   727
         Width           =   1605
      End
      Begin VB.TextBox txtCodGrupo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   7560
         TabIndex        =   13
         Top             =   705
         Width           =   795
      End
      Begin VB.TextBox txtCorrelativo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1500
         MaxLength       =   12
         TabIndex        =   12
         Top             =   720
         Width           =   1200
      End
      Begin VB.OptionButton optNum_Corre 
         Caption         =   "Correlativo"
         Height          =   270
         Left            =   195
         TabIndex        =   11
         Top             =   727
         Width           =   1245
      End
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   9945
         MaxLength       =   11
         TabIndex        =   10
         Top             =   720
         Width           =   630
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   495
         Left            =   12120
         TabIndex        =   20
         Top             =   180
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "/"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   3210
         TabIndex        =   26
         Tag             =   "Anexo Type"
         Top             =   315
         Width           =   90
      End
      Begin VB.Label Label8 
         Caption         =   "Ruc :"
         Height          =   180
         Left            =   1470
         TabIndex        =   25
         Tag             =   "Anexo Type"
         Top             =   345
         Width           =   435
      End
      Begin VB.Label Label6 
         Caption         =   "Nro Letra Proveedor"
         Height          =   180
         Left            =   9480
         TabIndex        =   24
         Tag             =   "Anexo Type"
         Top             =   352
         Width           =   1515
      End
      Begin VB.Label Label7 
         Caption         =   "Año :"
         Height          =   180
         Left            =   9480
         TabIndex        =   23
         Tag             =   "Anexo Type"
         Top             =   765
         Width           =   435
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Detalle"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   6810
      Left            =   195
      TabIndex        =   0
      Top             =   1380
      Width           =   13500
      Begin VB.TextBox txtImpTotal 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   315
         Left            =   6120
         TabIndex        =   4
         Text            =   "0.00"
         Top             =   6240
         Width           =   1245
      End
      Begin VB.TextBox txtImpRetencion 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   315
         Left            =   9360
         TabIndex        =   3
         Text            =   "0.00"
         Top             =   6240
         Width           =   1245
      End
      Begin VB.TextBox txtImpNeto 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   315
         Left            =   12000
         TabIndex        =   2
         Text            =   "0.00"
         Top             =   6240
         Width           =   1245
      End
      Begin GridEX20.GridEX gexLetra 
         Height          =   5760
         Left            =   90
         TabIndex        =   5
         Top             =   210
         Width           =   13290
         _ExtentX        =   23442
         _ExtentY        =   10160
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         GridLineStyle   =   2
         MethodHoldFields=   -1  'True
         Options         =   8
         RecordsetType   =   1
         AllowEdit       =   0   'False
         BorderStyle     =   2
         GroupByBoxVisible=   0   'False
         ImageWidth      =   0
         ImageHeight     =   0
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmLetra.frx":0000
         Column(2)       =   "frmLetra.frx":00C8
         FormatStylesCount=   9
         FormatStyle(1)  =   "frmLetra.frx":016C
         FormatStyle(2)  =   "frmLetra.frx":02A4
         FormatStyle(3)  =   "frmLetra.frx":0354
         FormatStyle(4)  =   "frmLetra.frx":0408
         FormatStyle(5)  =   "frmLetra.frx":04E0
         FormatStyle(6)  =   "frmLetra.frx":0598
         FormatStyle(7)  =   "frmLetra.frx":0678
         FormatStyle(8)  =   "frmLetra.frx":0A84
         FormatStyle(9)  =   "frmLetra.frx":0E94
         ImageCount      =   0
         PrinterProperties=   "frmLetra.frx":101C
      End
      Begin VB.Label Label4 
         Caption         =   "Importe Total :"
         Height          =   255
         Left            =   5040
         TabIndex        =   8
         Top             =   6240
         Width           =   1035
      End
      Begin VB.Label Label1 
         Caption         =   "Importe Retencion :"
         Height          =   255
         Left            =   7800
         TabIndex        =   7
         Top             =   6270
         Width           =   1395
      End
      Begin VB.Label Label2 
         Caption         =   "Importe Neto :"
         Height          =   255
         Left            =   10920
         TabIndex        =   6
         Top             =   6270
         Width           =   1035
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   600
      Left            =   5820
      TabIndex        =   27
      Top             =   8280
      Width           =   2010
      _ExtentX        =   3545
      _ExtentY        =   1058
      Custom          =   $"frmLetra.frx":11F4
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   980
      ControlHeigth   =   580
      ControlSeparator=   10
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   8490
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmLetra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public codigo As String
Public descripcion As String
Public Tipo As String

Private Sub Form_Load()
  Me.FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
  optProv_Click
  txtAno = Year(Date)
  carga_grid
End Sub

Sub carga_grid()
On Error GoTo hand
Dim Rs As ADODB.Recordset
Dim vBookmark  As Variant
Dim lRows As Long

    lRows = gexLetra.RowCount
    vBookmark = gexLetra.Row
    Set Rs = New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    If Trim(TxtCod_Anxo.Text) & txtCorrelativo & txtNroLetraProveedor & txtNumPropio = "" & txtCodGrupo Then Exit Sub
    Rs.Open "EXEC SG_CN_DocumView_Letras '" & Trim(TxtCod_TipoAnxo.Text) & "', '" & Trim(TxtCod_Anxo.Text) & "','" & txtCorrelativo & "'," & IIf(txtCodGrupo = "", 0, txtCodGrupo) & ",'" & txtNroLetraProveedor & "','" & txtNumPropio & "'", cCONNECT

    Set gexLetra.ADORecordset = Rs
    ConfiguraGrid
    If gexLetra.RowCount > 0 Then Totales Rs
    If gexLetra.RowCount > lRows Then
        gexLetra.Row = gexLetra.RowCount
    Else
        gexLetra.Row = vBookmark
    End If
    
    
    Set Rs = Nothing
    
Exit Sub
Resume
hand:
errores err.Number
Set Rs = Nothing
End Sub

Sub ConfiguraGrid()
Dim fmtCon As JSFmtCondition
    gexLetra.Columns("Observaciones").Visible = False
    gexLetra.Columns("cod_moneda").Visible = False
    gexLetra.Columns("Fec.Emision").Visible = False

    gexLetra.Columns("Correlativo").ColumnType = jgexIconAndText
    gexLetra.Columns("Provisionado").ColumnType = jgexIconAndText
    gexLetra.Columns("Correlativo").Width = 1515
    gexLetra.Columns("Nro Letra Proveedor").Width = 930
    gexLetra.Columns("Cod_Grupo").Width = 435
    gexLetra.Columns("Num Letra Banco").Width = 1155
    gexLetra.Columns("Fec.Emision").Width = 1500
    gexLetra.Columns("Fec.Vencimiento").Width = 1215
    gexLetra.Columns("Fecha Aceptacion").Width = 1125
    gexLetra.Columns("Importe factura").Width = 1035
    gexLetra.Columns("Intereses").Visible = False
    gexLetra.Columns("Total").Width = 1125
    gexLetra.Columns("Retencion").Width = 885
    gexLetra.Columns("Importe Letra").Width = 1095
    gexLetra.Columns("cod_moneda").Width = 1500
    gexLetra.Columns("Moneda").Width = 1500
    gexLetra.Columns("Monto Pagado").Width = 1170
    gexLetra.Columns("Status").Width = 795
    gexLetra.Columns("Nro Letra Propio").Width = 930
    gexLetra.Columns("Observaciones").Width = 1500
    gexLetra.Columns("Provisionado").Width = 1005
    gexLetra.Columns("EstadoLetra").Width = 1500
    gexLetra.Columns("Estatus Letra").Width = 1000
    gexLetra.Columns("Fec_Entrega_Prov").Caption = "Fec Entrega Prov"
    gexLetra.Columns("Fec_Entrega_Prov").Width = 1500
    
    gexLetra.Columns("COD_BANCO_LETRA").Width = 800
    gexLetra.Columns("nom_banco").Width = 2000

    Set fmtCon = gexLetra.FmtConditions.Add(gexLetra.Columns("Status").Index, jgexEqual, "P")
    fmtCon.FormatStyle.FontBold = True
    gexLetra.ColumnHeaderHeight = 500

    gexLetra.FrozenColumns = 2
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim vCorrelativo As String
Dim oRow  As Variant
Dim sCorr As String

Dim StrSql As String
    Select Case ActionName

        Case "GENERAVOUCHER"
            If gexLetra.RowCount = 0 Then Exit Sub
            StrSql = "Select flg_InterfaceContable from CN_Control"
            If DevuelveCampo(StrSql, cCONNECT) = "S" Then
                Call GENERA_VOUCHER
            Else
                MsgBox "Esta opcion no es valida para la empresa", vbInformation, Me.Caption
            End If
        Case "SALIR"
            Unload Me
    End Select
    
End Sub

Sub GENERA_VOUCHER()
On Error GoTo hand
Dim Rs As ADODB.Recordset
Dim StrSql As String
Dim i As Integer
Dim oCn As Object

    Set oCn = CreateObject("ADODB.Connection")
    oCn.CursorLocation = 3
    oCn.Open cCONNECT
    oCn.CommandTimeout = 900
    
    Set Rs = New ADODB.Recordset
    StrSql = "EXEC GENERA_ASIENTO_CONTABLE_CANJEFACTURASPORLETRAS '" & gexLetra.Value(gexLetra.Columns("Correlativo").Index) & "'"
    Rs.Open StrSql, oCn, 3, 4
    
    If Not Rs.EOF And Not Rs.BOF Then
        Rs.MoveFirst
        Call MsgBox("Se generó el Subdiario : " & Rs!Subdiario & "  Asiento: " & Str(Rs!Num_Registro), vbInformation, Me.Caption)
    End If
    
    Set Rs = Nothing
    
Exit Sub
hand:
errores err.Number
Set Rs = Nothing
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    carga_grid
End Sub

Private Sub gexLetra_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
Cancel = True
End Sub

Private Sub gexLetra_RowFormat(RowBuffer As GridEX20.JSRowData)
    If RowBuffer.Value(gexLetra.Columns("PROVISIONADO").Index) = "P" Then
        RowBuffer.CellStyle(gexLetra.Columns("PROVISIONADO").Index) = "PROVISIONADO"
    End If
    
    If RowBuffer.Value(gexLetra.Columns("PROVISIONADO").Index) = " " Then
        RowBuffer.CellStyle(gexLetra.Columns("CORRELATIVO").Index) = "NOPROVSIONADO"
    End If
End Sub

Private Sub optCod_Grupo_Click()
  Limpia_Busqueda
  txtCodGrupo.Enabled = True
  txtCodGrupo = 0
  txtCodGrupo.SetFocus
End Sub

Private Sub optNroPropio_Click()
  Limpia_Busqueda
  txtNumPropio.Enabled = True
  txtNumPropio.SetFocus
End Sub

Private Sub optNum_Corre_Click()
  Limpia_Busqueda
  txtCorrelativo.Enabled = True
  txtCorrelativo.SetFocus
End Sub

Private Sub optProv_Click()
Limpia_Busqueda

txtRuc.Enabled = True
TxtCod_Anxo.Enabled = True
TxtCod_TipoAnxo.Enabled = True
TxtDes_Anxo.Enabled = True
txtNroLetraProveedor.Enabled = True

End Sub

Sub Limpia_Busqueda()
  txtRuc = ""
  TxtCod_Anxo = ""
  TxtDes_Anxo = ""
  txtCodGrupo = ""
  txtCorrelativo = ""
  txtNroLetraProveedor = ""
  txtNumPropio = ""
  
  txtRuc.Enabled = False
  TxtCod_Anxo.Enabled = False
  TxtCod_TipoAnxo.Enabled = False
  TxtDes_Anxo.Enabled = False
  txtCodGrupo.Enabled = False
  txtCorrelativo.Enabled = False
  txtNroLetraProveedor.Enabled = False
  txtNumPropio.Enabled = False
  
End Sub

Private Sub TxtCod_Anxo_KeyPress(KeyAscii As Integer)

    txtCorrelativo = ""
    If KeyAscii = 13 Then
        If Trim(TxtCod_Anxo.Text) = "" Then
            TxtDes_Anxo.SetFocus
        Else
            If Trim(TxtCod_TipoAnxo.Text) = "" Then
                MsgBox "Elija el tipo de Proveedor primero", vbInformation, Me.Caption
                TxtCod_TipoAnxo.SetFocus
                Exit Sub
            End If
            
            If DevuelveCampo("select count(*) from CN_AnexosContables a, CN_TipoAnexoContable b where a.cod_tipanex=b.cod_tipanex and cod_anxo='" & TxtCod_Anxo.Text & "' and tip_anxcobpag='P'", cCONNECT) = 1 Then
                TxtDes_Anxo = DevuelveCampo("select des_anexo from CN_AnexosContables a, CN_TipoAnexoContable b where a.cod_tipanex=b.cod_tipanex and cod_anxo='" & TxtCod_Anxo.Text & "' and tip_anxcobpag='P'", cCONNECT)
                FunctButt2.SetFocus
            Else
                MsgBox "El codigo no existe", vbInformation
            End If
        End If
    Else
        Call SoloNumeros(TxtCod_Anxo, KeyAscii, False, 0, 5)
    End If
End Sub

Private Sub TxtCod_TipoAnxo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(TxtCod_TipoAnxo.Text) <> "" Then
            If DevuelveCampo("select count(*) from CN_TipoAnexoContable where tip_anxcobpag='P' and cod_tipanex='" & Trim(TxtCod_TipoAnxo.Text) & "'", cCONNECT) = 0 Then
                MsgBox "El codigo no existe", vbInformation, Me.Caption
                TxtCod_TipoAnxo.Text = ""
            Else
                TxtCod_Anxo.SetFocus
            End If
        Else
            TxtCod_Anxo.SetFocus
        End If
    End If
End Sub

Private Sub txtCodGrupo_Change()
  If txtCodGrupo = "" Then txtCodGrupo = 0
End Sub

Private Sub txtCodGrupo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then FunctButt2.SetFocus
End Sub

Private Sub txtCorrelativo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
  txtCorrelativo = Format(txtCorrelativo, "000000000000")
  FunctButt2.SetFocus
End If
End Sub

Private Sub TxtDes_Anxo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then

            Set frmBusqGeneral.oParent = Me
                frmBusqGeneral.sQuery = "EXEC UP_SHOW_CN_AnexosContables '" & Trim(TxtCod_TipoAnxo.Text) & "','" & Trim(TxtDes_Anxo.Text) & "'"
                frmBusqGeneral.CARGAR_DATOS
                frmBusqGeneral.Show 1
            If codigo <> "" Then
                TxtCod_Anxo.Text = codigo
                TxtDes_Anxo.Text = descripcion
                If Tipo <> "" Then TxtCod_TipoAnxo.Text = Tipo
                FunctButt2.SetFocus
            Else
                TxtCod_Anxo.Text = ""
                TxtDes_Anxo.Text = ""
            End If
            codigo = ""
            descripcion = ""
            Tipo = ""
'        End If
    End If

End Sub


Sub Totales(RS1 As ADODB.Recordset)

Dim Total, Retencion, Neto, Factor As Double

Total = 0: Retencion = 0: Neto = 0
With RS1
  .MoveFirst
  Do While Not .EOF
    Total = Total + !Total
    Retencion = Retencion + !Retencion
    Neto = Neto + ![Importe Letra]
    .MoveNext
  Loop
End With
txtImpTotal = Total
txtImpRetencion = Retencion
txtImpNeto = Neto
Set RS1 = Nothing

End Sub

Private Sub txtNroLetraProveedor_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then FunctButt2.SetFocus
End Sub

Private Sub txtNumPropio_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
  txtNumPropio = Format(txtNumPropio, "000000")
  FunctButt2.SetFocus
End If
End Sub

Private Sub TxtRuc_KeyPress(KeyAscii As Integer)
Dim StrSql As String
    If KeyAscii = vbKeyReturn Then
        StrSql = "SELECT Cod_TipAnEx FROM CN_AnexosContables WHERE num_ruc = '" & txtRuc.Text & "' AND COD_TIPANEX ='P'"
        TxtCod_TipoAnxo.Text = Trim(DevuelveCampo(StrSql, cCONNECT))

        StrSql = "SELECT Cod_Anxo FROM CN_AnexosContables WHERE num_ruc = '" & txtRuc.Text & "' AND COD_TIPANEX ='P'"
        TxtCod_Anxo.Text = Trim(DevuelveCampo(StrSql, cCONNECT))

        StrSql = "SELECT Des_Anexo FROM CN_AnexosContables WHERE num_ruc = '" & txtRuc.Text & "' AND COD_TIPANEX ='P'"
        TxtDes_Anxo.Text = Trim(DevuelveCampo(StrSql, cCONNECT))
        
        If TxtDes_Anxo.Text <> "" Then FunctButt2.SetFocus
        
    End If
End Sub
