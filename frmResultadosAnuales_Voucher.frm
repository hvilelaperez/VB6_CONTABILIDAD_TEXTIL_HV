VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmResultadosAnuales_Voucher 
   Caption         =   "Detalle de Resultados por Cuenta-Ano-Mes"
   ClientHeight    =   7035
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12930
   LinkTopic       =   "Form1"
   ScaleHeight     =   7035
   ScaleWidth      =   12930
   StartUpPosition =   3  'Windows Default
   Begin GridEX20.GridEX GridEX1 
      Height          =   4995
      Left            =   120
      TabIndex        =   0
      Top             =   1320
      Width           =   12570
      _ExtentX        =   22172
      _ExtentY        =   8811
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      SelectionStyle  =   1
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmResultadosAnuales_Voucher.frx":0000
      DataMode        =   1
      FontName        =   "Verdana"
      BackColorBkg    =   15725040
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmResultadosAnuales_Voucher.frx":0352
      Column(2)       =   "frmResultadosAnuales_Voucher.frx":041A
      Column(3)       =   "frmResultadosAnuales_Voucher.frx":04BE
      Column(4)       =   "frmResultadosAnuales_Voucher.frx":0562
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmResultadosAnuales_Voucher.frx":063E
      FormatStyle(2)  =   "frmResultadosAnuales_Voucher.frx":076A
      FormatStyle(3)  =   "frmResultadosAnuales_Voucher.frx":081A
      FormatStyle(4)  =   "frmResultadosAnuales_Voucher.frx":08CE
      FormatStyle(5)  =   "frmResultadosAnuales_Voucher.frx":09A6
      FormatStyle(6)  =   "frmResultadosAnuales_Voucher.frx":0A5E
      FormatStyle(7)  =   "frmResultadosAnuales_Voucher.frx":0B3E
      FormatStyle(8)  =   "frmResultadosAnuales_Voucher.frx":0FF6
      ImageCount      =   1
      ImagePicture(1) =   "frmResultadosAnuales_Voucher.frx":1442
      PrinterProperties=   "frmResultadosAnuales_Voucher.frx":1794
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   525
      Left            =   5123
      TabIndex        =   1
      Top             =   6390
      Width           =   2685
      _ExtentX        =   4736
      _ExtentY        =   926
      Custom          =   $"frmResultadosAnuales_Voucher.frx":196C
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   500
      ControlSeparator=   40
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      Caption         =   "Cuenta"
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
      Left            =   6960
      TabIndex        =   11
      Top             =   600
      Width           =   615
   End
   Begin VB.Label lblCuenta 
      AutoSize        =   -1  'True
      Caption         =   "[CUENTA]"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   8160
      TabIndex        =   10
      Top             =   600
      Width           =   735
   End
   Begin VB.Line Line5 
      X1              =   6960
      X2              =   11640
      Y1              =   840
      Y2              =   840
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Mes"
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
      Left            =   6960
      TabIndex        =   9
      Top             =   240
      Width           =   330
   End
   Begin VB.Label lblMes 
      AutoSize        =   -1  'True
      Caption         =   "[MES]"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   8160
      TabIndex        =   8
      Top             =   240
      Width           =   450
   End
   Begin VB.Line Line4 
      X1              =   6960
      X2              =   9360
      Y1              =   480
      Y2              =   480
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Año"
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
      Left            =   120
      TabIndex        =   7
      Top             =   240
      Width           =   330
   End
   Begin VB.Label lblANO 
      AutoSize        =   -1  'True
      Caption         =   "[AÑO]"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   1560
      TabIndex        =   6
      Top             =   240
      Width           =   465
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Moneda"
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
      Left            =   120
      TabIndex        =   5
      Top             =   600
      Width           =   660
   End
   Begin VB.Label lblMONEDA 
      AutoSize        =   -1  'True
      Caption         =   "[MONEDA]"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   1560
      TabIndex        =   4
      Top             =   600
      Width           =   825
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Descripción"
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
      Left            =   120
      TabIndex        =   3
      Top             =   960
      Width           =   990
   End
   Begin VB.Label lblDESCRIPCION 
      AutoSize        =   -1  'True
      Caption         =   "[DESCRIPCION]"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   1560
      TabIndex        =   2
      Top             =   960
      Width           =   1125
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   2520
      Y1              =   480
      Y2              =   480
   End
   Begin VB.Line Line2 
      X1              =   120
      X2              =   4800
      Y1              =   840
      Y2              =   840
   End
   Begin VB.Line Line3 
      X1              =   120
      X2              =   6120
      Y1              =   1200
      Y2              =   1200
   End
End
Attribute VB_Name = "frmResultadosAnuales_Voucher"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public codigo As String
Public descripcion As String
Public sAno As String
Public sDescripcion As String
Public sMes As String
Public sCod_Ctacont As String
Public sTipo As String


Public sCuenta As String





Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
        Case "SALIR"
            Unload Me
    End Select
End Sub


'************************************************************************************************************************************************************************************
'--> PROCEDIMIENTOS DE USUARIO
'************************************************************************************************************************************************************************************
'
Public Sub Buscar()
On Error GoTo dprDepurar

Dim sSql As String

sSql = "exec cn_resultados_muestra_detalle_vouchers '" & sCuenta & "', '" & sAno & "', '" & sMes & "', '" & sTipo & "'"


Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSql, cCONNECT)

'SeteaGrid1
GridEX1.ContinuousScroll = True

Exit Sub

dprDepurar:
errores err.Number

End Sub

Private Sub Imprimir()
'   On Error GoTo ERROR
'
'   If GridEX1.ADORecordset.RecordCount > 0 Then
'        Dim oo As Object, vRutaLogo As Variant
'        Dim sRutaLogo As String
'        Dim sAño As String
'        Dim sMoneda As String
'        Dim strSQL As String
'
'        strSQL = "SELECT Ruta_Logo From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
'        sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
'        sRutaLogo = CStr(IIf(IsNull(sRutaLogo), "", sRutaLogo))
'
'        sMoneda = lblMONEDA
'        sAño = lblANO
'        Set oo = CreateObject("excel.application")
'        oo.Workbooks.Open vRuta & "\RptResultadosAnualesVOUCHER.XLT"
'        oo.DisplayAlerts = False
'        oo.Visible = True
'
'        oo.Run "REPORTE", CStr(sRutaLogo), GridEX1.ADORecordset, UCase(sMoneda), sAño, UCase(lblDESCRIPCION), UCase(lblMes), UCase(lblCuenta)
'
'        Set oo = Nothing
'   Else
'        MsgBox "No se han encontrado datos para imprirmir....", vbInformation
'   End If
'   Exit Sub
'
'ERROR:
'    ErrorHandler err, "[RESULTADOS ANUALES] : DETALLE"
End Sub



