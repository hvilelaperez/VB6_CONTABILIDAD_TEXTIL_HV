VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmProvision_DrawBack 
   Caption         =   "Provisión DrawBack"
   ClientHeight    =   6090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8910
   LinkTopic       =   "Form1"
   ScaleHeight     =   6090
   ScaleWidth      =   8910
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   4095
      Left            =   120
      TabIndex        =   7
      Top             =   1800
      Width           =   8655
      Begin VB.TextBox TxtTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C000&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6000
         TabIndex        =   11
         Top             =   3720
         Width           =   1215
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   3255
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   7095
         _ExtentX        =   12515
         _ExtentY        =   5741
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "FrmProvision_DrawBack.frx":0000
         Column(2)       =   "FrmProvision_DrawBack.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "FrmProvision_DrawBack.frx":016C
         FormatStyle(2)  =   "FrmProvision_DrawBack.frx":02A4
         FormatStyle(3)  =   "FrmProvision_DrawBack.frx":0354
         FormatStyle(4)  =   "FrmProvision_DrawBack.frx":0408
         FormatStyle(5)  =   "FrmProvision_DrawBack.frx":04E0
         FormatStyle(6)  =   "FrmProvision_DrawBack.frx":0598
         ImageCount      =   0
         PrinterProperties=   "FrmProvision_DrawBack.frx":0678
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   3240
         Left            =   7320
         TabIndex        =   9
         Top             =   240
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   5715
         Custom          =   $"FrmProvision_DrawBack.frx":0850
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   1000
         ControlSeparator=   110
      End
      Begin VB.Label Label4 
         Caption         =   "Total ($/.) :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   4920
         TabIndex        =   10
         Top             =   3720
         Width           =   1095
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Busqueda"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   8655
      Begin VB.CommandButton CmdBuscar 
         Caption         =   "Buscar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   7320
         TabIndex        =   6
         Top             =   240
         Width           =   1215
      End
      Begin VB.TextBox TxtMes 
         Height          =   285
         Left            =   840
         MaxLength       =   2
         TabIndex        =   5
         Top             =   720
         Width           =   735
      End
      Begin VB.TextBox TxtAnio 
         Height          =   285
         Left            =   840
         MaxLength       =   4
         TabIndex        =   0
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label2 
         Caption         =   "Mes :"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   720
         Width           =   495
      End
      Begin VB.Label Label1 
         Caption         =   "Año :"
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   360
         Width           =   495
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      Caption         =   "Provisión de DrawBack"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2520
      TabIndex        =   2
      Top             =   120
      Width           =   3255
   End
End
Attribute VB_Name = "FrmProvision_DrawBack"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub CmdBuscar_Click()
    Cargar
End Sub

Private Sub Cargar()
    Dim strSQL As String
    Dim iReg As Integer
    Dim sum As Double
    strSQL = "EXEC CN_VENTAS_FACTURAS_EXPO_SUJETAS_DRAW_BACK '" & TxtAnio.Text & "','" & TxtMes.Text & "','N', 'USD', 'DB'"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    GridEX1.FrozenColumns = 1

    GridEX1.Columns("factura").Width = 1200
    GridEX1.Columns("fec_emidoc").Width = 1100
    GridEX1.Columns("cliente").Width = 2500
    GridEX1.Columns("moneda").Width = 700
    GridEX1.Columns("imp_fob").Width = 800
    GridEX1.Columns("imp_fob_dol_dua").Width = 1100
    GridEX1.Columns("sel").Width = 0
    GridEX1.Columns("imp_flete_aereo").Width = 800
    GridEX1.Columns("imp_descuento_penalidad").Width = 1100
    GridEX1.Columns("por_comision").Width = 1100
    GridEX1.Columns("imp_comision").Width = 1100
    GridEX1.Columns("neto").Width = 1100
    GridEX1.Columns("num_dua").Width = 2000
    GridEX1.Columns("tipo_venta").Width = 3000
    GridEX1.Columns("tipo_cambio").Width = 1100
    GridEX1.Columns("num_corre").Width = 1200
    GridEX1.Columns("NETO_EN_usd").Width = 1100
    GridEX1.Columns("importe_draw").Width = 1100
    GridEX1.Columns("SUM_DRAW").Width = 0
    
    GridEX1.Columns("fec_emidoc").Caption = "FEC. EMISIÓN"
    GridEX1.Columns("tipo_embarque").Caption = "TIPO EMBARQUE"
    GridEX1.Columns("imp_fob").Caption = "FOB"
    GridEX1.Columns("imp_fob_dol_dua").Caption = "FOB DUA($/)"
    GridEX1.Columns("imp_total").Caption = "TOTAL"
    GridEX1.Columns("imp_flete_aereo").Caption = "FLETE AEREO"
    GridEX1.Columns("imp_descuento_penalidad").Caption = "DESC.PENALIDAD"
    GridEX1.Columns("por_comision").Caption = "POR COMISION"
    GridEX1.Columns("imp_comision").Caption = "COMISION"
    GridEX1.Columns("num_dua").Caption = "DUA"
    GridEX1.Columns("tipo_venta").Caption = "TIPO VENTA"
    GridEX1.Columns("tipo_cambio").Caption = "T. CAMBIO"
    GridEX1.Columns("num_corre").Caption = "CORRELATIVO"
    GridEX1.Columns("NETO_EN_USD").Caption = "NETO($/.)"
    GridEX1.Columns("importe_draw").Caption = "IMP. DRAW"

''''''''''    For iReg = 1 To GridEX1.RowCount
''''''''''     GridEX1.Row = iReg
''''''''''           sum = sum + GridEX1.Value(GridEX1.Columns("importe_draw").Index)
''''''''''    Next

        
    TxtTotal.Text = Format(GridEX1.Value(GridEX1.Columns("SUM_DRAW").Index), "#,###.00")
    
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Reporte
        
        Case "VOUCHER"
            Generar_Voucher
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub Reporte()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim strSQL As String
    
    ''''strSQL = "cf_muestra_pendientes_kgs_lavado_pano"

    ''''Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If GridEX1.RowCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptProvision_Drawback.XLT"
    oo.Visible = True
    oo.displayalerts = False
    
    oo.Run "reporte", sRutaLogo, GridEX1.ADORecordset, "AÑO : " & TxtAnio & "   MES :" & UCase(DevuelveMes(Format(TxtMes, "00"), "1"))
    
    
    
  
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub Generar_Voucher()
    On Error GoTo Err_Salvar
    Dim strSQL As String
    
    strSQL = "exec CN_VENTAS_GENERA_PROVISION_DRAWBACK '" & TxtAnio & "','" & TxtMes & "','" & vusu & "','" & ComputerName & "'"
    
    ExecuteCommandSQL cCONNECT, strSQL
    MsgBox "Proceso Concluyo Satisfactoriamente"
    
Exit Sub
Err_Salvar:
    errores err.Number
End Sub

Private Sub TxtAnio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then TxtMes.SetFocus
End Sub


Private Sub TxtMes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TxtMes = Format(TxtMes, "00")
        CmdBuscar.SetFocus
    End If
    
End Sub
