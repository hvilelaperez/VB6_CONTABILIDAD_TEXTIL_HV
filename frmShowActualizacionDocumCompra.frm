VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.ocx"
Begin VB.Form frmShowActualizacionDocumCompra 
   Caption         =   "Actualización Masiva de Documentos de Compra - Detracciones"
   ClientHeight    =   5220
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9390
   LinkTopic       =   "Form1"
   ScaleHeight     =   5220
   ScaleWidth      =   9390
   StartUpPosition =   2  'CenterScreen
   Begin MSComDlg.CommonDialog CD1 
      Left            =   6600
      Top             =   4440
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos"
      Height          =   780
      Left            =   45
      TabIndex        =   0
      Top             =   30
      Width           =   9270
      Begin VB.CommandButton CmdActualizar 
         Caption         =   "&Actualizar Información"
         Height          =   375
         Left            =   7200
         TabIndex        =   5
         Top             =   230
         Width           =   1935
      End
      Begin VB.TextBox txtRuta 
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   1
         Text            =   "C:\CargaMasiva\Detracciones\SUNAT_FORMATO_IMPORT_DETRACCIONES.TXT"
         Top             =   330
         Width           =   5940
      End
      Begin VB.Label Label1 
         Caption         =   "Ubicación :"
         Height          =   210
         Left            =   120
         TabIndex        =   2
         Tag             =   "Document Type"
         Top             =   330
         Width           =   1890
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   3600
      TabIndex        =   3
      Top             =   4440
      Width           =   2085
      _ExtentX        =   3678
      _ExtentY        =   1191
      Custom          =   $"frmShowActualizacionDocumCompra.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3435
      Left            =   30
      TabIndex        =   4
      Top             =   885
      Width           =   9270
      _ExtentX        =   16351
      _ExtentY        =   6059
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
      ImagePicture1   =   "frmShowActualizacionDocumCompra.frx":0093
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmShowActualizacionDocumCompra.frx":03E5
      Column(2)       =   "frmShowActualizacionDocumCompra.frx":04AD
      Column(3)       =   "frmShowActualizacionDocumCompra.frx":0551
      Column(4)       =   "frmShowActualizacionDocumCompra.frx":05F5
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowActualizacionDocumCompra.frx":06D1
      FormatStyle(2)  =   "frmShowActualizacionDocumCompra.frx":0809
      FormatStyle(3)  =   "frmShowActualizacionDocumCompra.frx":08B9
      FormatStyle(4)  =   "frmShowActualizacionDocumCompra.frx":096D
      FormatStyle(5)  =   "frmShowActualizacionDocumCompra.frx":0A45
      FormatStyle(6)  =   "frmShowActualizacionDocumCompra.frx":0AFD
      FormatStyle(7)  =   "frmShowActualizacionDocumCompra.frx":0BDD
      FormatStyle(8)  =   "frmShowActualizacionDocumCompra.frx":1095
      ImageCount      =   1
      ImagePicture(1) =   "frmShowActualizacionDocumCompra.frx":14E1
      PrinterProperties=   "frmShowActualizacionDocumCompra.frx":1833
   End
   Begin VB.Label LblValidaArchivo 
      AutoSize        =   -1  'True
      Caption         =   "::: EL ARCHIVO NO EXISTE :::"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   180
      Left            =   120
      TabIndex        =   6
      Top             =   4480
      Visible         =   0   'False
      Width           =   1980
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   7320
      Top             =   4440
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmShowActualizacionDocumCompra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Private Sub cmdActualizar_Click()
On Error GoTo errx
Dim ssql As String, cCONNECTsa As String, Ruta As String
Call ValidaArchivo
If LblValidaArchivo.Visible = True Then MsgBox "El archivo no Existe!!": Exit Sub

If vemp = "01" Or vemp = "63" Then
    cCONNECTsa = "Provider=SQLOLEDB.1;Persist Security Info=False;User ID=sa;pwd=1234567890;Initial Catalog=ONLY_STAR;Data Source=SERVERDATA"
ElseIf vemp = "07" Then
    cCONNECTsa = "Provider=SQLOLEDB.1;Persist Security Info=False;User ID=sa;pwd=1234567890;Initial Catalog=PRECOTEX_TEXTIL;Data Source=SERVERDATA"
ElseIf vemp = "54" Then
    cCONNECTsa = "Provider=SQLOLEDB.1;Persist Security Info=False;User ID=sa;pwd=1234567890;Initial Catalog=SMART;Data Source=SERVERDATA"
ElseIf vemp = "56" Then
    cCONNECTsa = "Provider=SQLOLEDB.1;Persist Security Info=False;User ID=sa;pwd=1234567890;Initial Catalog=VYD;Data Source=SERVERDATA"
ElseIf vemp = "72" Then
    cCONNECTsa = "Provider=SQLOLEDB.1;Persist Security Info=False;User ID=sa;pwd=1234567890;Initial Catalog=COMEDOR_ALI;Data Source=SERVERDATA"
ElseIf vemp = "77" Then
    cCONNECTsa = "Provider=SQLOLEDB.1;Persist Security Info=False;User ID=sa;pwd=1234567890;Initial Catalog=DBSABOR_CRIOLLO;Data Source=SERVERDATA"
ElseIf vemp = "78" Then
    cCONNECTsa = "Provider=SQLOLEDB.1;Persist Security Info=False;User ID=sa;pwd=1234567890;Initial Catalog=DBKAPRA;Data Source=SERVERDATA"
Else
    cCONNECTsa = ""
End If

Ruta = "\\" + ComputerName + Mid(txtRuta.Text, 3, 200)
ssql = "CN_Actualiza_InfoDetracciones '" & Ruta & "'"

ExecuteSQL cCONNECTsa, ssql
If kMESSAGE_INF_PROCESS_SATISFACTO = 102 Then
   Screen.MousePointer = vbHourglass
   ssql = "update cn_sunat_import_detracciones set [Monto Deposito]=replace(replace([Monto Deposito],'.',''),',','')   where [Monto Deposito] <> 'Monto Deposito'"
   ExecuteSQL cCONNECT, ssql
   
   ssql = "EXEC CN_IMPORTA_DETRACCIONES_SUNAT_ACTUALIZA_CN_DOCUM"
   ExecuteSQL cCONNECT, ssql
   
   ssql = "Select * from TemporalEventoActualizacion"
   Set GridEX1.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)
   
   SeteaGrid1
   GridEX1.ContinuousScroll = True
   Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
   Screen.MousePointer = vbDefault
   Exit Sub
End If

errx:
    errores err.Number
    Screen.MousePointer = vbDefault

End Sub

Private Sub Form_Load()

   Call ValidaArchivo

   Set GridEX1.ADORecordset = CargarRecordSetDesconectado("Select Observaciones=''", cCONNECT)
   SeteaGrid1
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

Private Sub SeteaGrid1()
    GridEX1.Columns("Observaciones").Width = 9500
End Sub

Private Sub ValidaArchivo()
    If Dir("C:\CargaMasiva", vbDirectory) = vbNullString Then
       'Crea la carpeta
       Call MkDir("C:\CargaMasiva")
    End If
    
    If Dir("C:\CargaMasiva\Detracciones", vbDirectory) = vbNullString Then
       'Crea la Sub-Carpeta
       Call MkDir("C:\CargaMasiva\Detracciones")
    End If
        
    If Dir$(txtRuta.Text) = "" Then
       LblValidaArchivo.Visible = True
    Else
       LblValidaArchivo.Visible = False
    End If
End Sub

Private Sub Reporte()
Dim oo As Object
Dim Ruta As String, Rs As New ADODB.Recordset
On Error GoTo errReporte

Set Rs = CargarRecordSetDesconectado("Select * from TemporalEventoActualizacion", cCONNECT)

If Rs.BOF And Rs.EOF Then
  MsgBox "No hay Registro q Imprimir", vbInformation, "AVISO"
  Exit Sub
End If

Ruta = vRuta & "\rpActualizacionMasivaSunatDetracciones.XLT"
Set oo = CreateObject("excel.application")
oo.workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False
oo.run "Reporte", Rs, "Actualización Masiva Documentos Compra - Detracciones"
Set oo = Nothing

Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Reporte"
End Sub




