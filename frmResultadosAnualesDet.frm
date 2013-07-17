VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmResultadosAnualesDet 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Detalle de Resultados Por Tipo-Descripcion"
   ClientHeight    =   7380
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   13845
   LinkTopic       =   "Form1"
   ScaleHeight     =   7380
   ScaleWidth      =   13845
   StartUpPosition =   3  'Windows Default
   Begin GridEX20.GridEX GridEX1 
      Height          =   4995
      Left            =   240
      TabIndex        =   0
      Top             =   1440
      Width           =   13410
      _ExtentX        =   23654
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
      ImagePicture1   =   "frmResultadosAnualesDet.frx":0000
      DataMode        =   1
      FontName        =   "Arial"
      GridLines       =   2
      BackColorBkg    =   15725040
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmResultadosAnualesDet.frx":0352
      Column(2)       =   "frmResultadosAnualesDet.frx":041A
      Column(3)       =   "frmResultadosAnualesDet.frx":04BE
      Column(4)       =   "frmResultadosAnualesDet.frx":0562
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmResultadosAnualesDet.frx":063E
      FormatStyle(2)  =   "frmResultadosAnualesDet.frx":0766
      FormatStyle(3)  =   "frmResultadosAnualesDet.frx":0816
      FormatStyle(4)  =   "frmResultadosAnualesDet.frx":08CA
      FormatStyle(5)  =   "frmResultadosAnualesDet.frx":09A2
      FormatStyle(6)  =   "frmResultadosAnualesDet.frx":0A5A
      FormatStyle(7)  =   "frmResultadosAnualesDet.frx":0B3A
      FormatStyle(8)  =   "frmResultadosAnualesDet.frx":0FF2
      ImageCount      =   1
      ImagePicture(1) =   "frmResultadosAnualesDet.frx":143E
      PrinterProperties=   "frmResultadosAnualesDet.frx":1790
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   5362
      TabIndex        =   1
      Top             =   6540
      Width           =   3120
      _ExtentX        =   5503
      _ExtentY        =   1191
      Custom          =   $"frmResultadosAnualesDet.frx":1968
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin VB.Line Line3 
      X1              =   240
      X2              =   6240
      Y1              =   1200
      Y2              =   1200
   End
   Begin VB.Line Line2 
      X1              =   240
      X2              =   4920
      Y1              =   840
      Y2              =   840
   End
   Begin VB.Line Line1 
      X1              =   240
      X2              =   2640
      Y1              =   480
      Y2              =   480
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
      Left            =   1680
      TabIndex        =   7
      Top             =   960
      Width           =   1125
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
      Left            =   240
      TabIndex        =   6
      Top             =   960
      Width           =   990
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
      Left            =   1680
      TabIndex        =   5
      Top             =   600
      Width           =   825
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
      Left            =   240
      TabIndex        =   4
      Top             =   600
      Width           =   660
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
      Left            =   1680
      TabIndex        =   3
      Top             =   240
      Width           =   465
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
      Left            =   240
      TabIndex        =   2
      Top             =   240
      Width           =   330
   End
End
Attribute VB_Name = "frmResultadosAnualesDet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public sAno As String
Public sDescripcion As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR": Call Imprimir
        Case "DETALLE": Call VER_DETALLE
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub GridEX1_DblClick()
    Call VER_DETALLE
End Sub



'************************************************************************************************************************************************************************************
'--> PROCEDIMIENTOS DE USUARIO
'************************************************************************************************************************************************************************************
Private Sub VER_DETALLE()
    If GridEX1.Col < 3 Then
        MsgBox "Ubique el puntero sobre un mes y realize" & vbNewLine & "la consulta...", vbExclamation
        Exit Sub
    End If
    Load frmResultadosAnuales_Voucher
    With frmResultadosAnuales_Voucher
        .sAno = sAno
        Select Case UCase(Trim(GridEX1.Columns(GridEX1.Col).Caption))
            Case "ENERO": .sMes = "01"
            Case "FEBRERO": .sMes = "02"
            Case "MARZO": .sMes = "03"
            Case "ABRIL": .sMes = "04"
            Case "MAYO": .sMes = "05"
            Case "JUNIO": .sMes = "06"
            Case "JULIO": .sMes = "07"
            Case "AGOSTO": .sMes = "08"
            Case "SETIEMBRE": .sMes = "09"
            Case "OCTUBRE": .sMes = "10"
            Case "NOVIEMBRE": .sMes = "11"
            Case "DICIEMBRE": .sMes = "12"
        End Select
        .sCuenta = GridEX1.Value(GridEX1.Columns("CUENTA").Index)
        .sTipo = GridEX1.Value(GridEX1.Columns("TIPO").Index)
        
        .lblANO = lblANO
        .lblMONEDA = lblMONEDA
        .lblDESCRIPCION = lblDESCRIPCION
        .lblCuenta = GridEX1.Value(GridEX1.Columns("CUENTA").Index)
        .lblMes = UCase(Trim(GridEX1.Columns(GridEX1.Col).Caption))
        
        .Buscar
        .Show vbModal
    End With
    Set frmResultadosAnuales_Voucher = Nothing
End Sub

Public Sub Buscar()
    On Error GoTo dprDepurar
    Dim sSql As String

    sSql = "exec CN_RESULTADOS_MUESTRA_DETALLE_CUENTA_ANO_TIPO '" & sAno & "', '" & sDescripcion & "'"
    sSql = VBsprintf(sSql, sAno, sDescripcion)

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSql, cCONNECT)

    SeteaGrid1
    GridEX1.ContinuousScroll = True

    Exit Sub
dprDepurar:
    errores err.Number
End Sub


Private Sub SeteaGrid1()
   With GridEX1
        .Columns("CUENTA").Width = 900
        .Columns("DESCRIPCION").Width = 2700
        Dim i As Byte
        For i = 3 To 14
            .Columns(i).Width = 1150
            .Columns(i).Format = "### ###,###.00"
        Next i
        .Columns("TIPO").Width = 0
    End With
End Sub


Private Sub Imprimir()
   On Error GoTo ERROR
      
   If GridEX1.ADORecordset.RecordCount > 0 Then
        Dim oo As Object, vRutaLogo As Variant
        Dim sRutaLogo As String
        Dim sAño As String
        Dim sMoneda As String
        Dim strSQL As String
    
        strSQL = "SELECT Ruta_Logo From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
        sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
        sRutaLogo = CStr(IIf(IsNull(sRutaLogo), "", sRutaLogo))
        
        sMoneda = lblMONEDA
        sAño = lblANO
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open vRuta & "\RptResultadosAnualesTipoDescripcion.XLT"
        oo.DisplayAlerts = False
        oo.Visible = True
                
        oo.Run "REPORTE", CStr(sRutaLogo), GridEX1.ADORecordset, UCase(sMoneda), sAño, UCase(lblDESCRIPCION)
                
        Set oo = Nothing
   Else
        MsgBox "No se han encontrado datos para imprirmir....", vbInformation
   End If
   Exit Sub
   
ERROR:
    ErrorHandler err, "[RESULTADOS ANUALES] : DETALLE"
End Sub

