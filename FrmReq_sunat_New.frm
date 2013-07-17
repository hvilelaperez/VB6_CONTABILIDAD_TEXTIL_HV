VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmReq_sunat_New 
   Caption         =   "Libros Electrónicos"
   ClientHeight    =   5730
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   5145
   LinkTopic       =   "Form1"
   ScaleHeight     =   5730
   ScaleWidth      =   5145
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Parámetros"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   900
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   4935
      Begin VB.Frame FraOpciones 
         BorderStyle     =   0  'None
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   1545
         Visible         =   0   'False
         Width           =   7215
      End
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1560
         MaxLength       =   4
         TabIndex        =   1
         Top             =   360
         Width           =   540
      End
      Begin VB.TextBox txtPeriodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2160
         MaxLength       =   2
         TabIndex        =   2
         Top             =   360
         Width           =   360
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año / Período:"
         Height          =   195
         Left            =   360
         TabIndex        =   5
         Tag             =   "Document Type"
         Top             =   360
         Width           =   1065
      End
   End
   Begin VB.Frame FraTipos 
      Caption         =   "Tipos Formatos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2760
      Left            =   120
      TabIndex        =   0
      Top             =   1200
      Width           =   4935
      Begin VB.OptionButton optRegistroVentas 
         Caption         =   "14.1 Registro de Ventas"
         Height          =   195
         Left            =   240
         TabIndex        =   11
         Top             =   1800
         Width           =   3375
      End
      Begin VB.OptionButton optRegistroCompras 
         Caption         =   "  8.1 Registro Compras"
         Height          =   255
         Left            =   240
         TabIndex        =   10
         Top             =   1440
         Width           =   3255
      End
      Begin VB.OptionButton optLibroMayor 
         Caption         =   "  6.1 Libro Mayor"
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   1080
         Width           =   3615
      End
      Begin VB.OptionButton optLibroDiario 
         Caption         =   "  5.1 Libro Diario "
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   360
         Value           =   -1  'True
         Width           =   1935
      End
      Begin VB.OptionButton optLibroDiarioSimp 
         Caption         =   "  5.2 Libro Diario Formato Simplificado"
         Height          =   255
         Left            =   240
         TabIndex        =   7
         Top             =   720
         Width           =   3975
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   1560
      Left            =   120
      TabIndex        =   6
      Top             =   4080
      Width           =   4950
      _ExtentX        =   8731
      _ExtentY        =   2752
      Custom          =   $"FrmReq_sunat_New.frx":0000
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   4900
      ControlHeigth   =   500
      ControlSeparator=   20
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   4560
      Top             =   840
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmReq_sunat_New"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

    Dim strSql1 As String
    Dim xRs As ADODB.Recordset
    Dim TITULO As String
    Dim strNameFile As String
    
    Dim strRuc As String
                            
                            
    strRuc = DevuelveCampo("SELECT RTRIM(dbo.TG_Devuelve_RUC_Fabrica())", cCONNECT)
    
    Select Case ActionName
        Case "GENERARTXT"
            If optLibroDiario.Value = True Then
                TITULO = optLibroDiario.Caption
                strSql1 = "exec CN_LIBROS_ELECTRONICOS_05_1_LIBRO_DIARIO '" & txtAno.Text & "','" & txtPeriodo.Text & "','T'"
                Set xRs = GetRecordset(cCONNECT, strSql1)
                                
                strNameFile = "C:\LE" & strRuc & txtAno.Text & txtPeriodo.Text & "00050100001111.TXT"
                'strNameFile = "c:\LERRRRRRRRRRRAAAAMM0005010000OIM1.TXT"
                '                  LE2041810815120121200050100001111
                '33 caracteres
                Open strNameFile For Output As #1
                Do While Not xRs.EOF
                    Plin xRs!Datos
                    xRs.MoveNext
                Loop
                xRs.Close
                Set xRs = Nothing
                Close #1
                Call MsgBox("Proceso terminó satisfactoriamente", vbInformation, "Generacion")
            End If
            
            If optLibroDiarioSimp.Value = True Then
                TITULO = optLibroDiarioSimp.Caption
                strSql1 = "exec CN_LIBROS_ELECTRONICOS_05_1_LIBRO_DIARIO '" & txtAno.Text & "','" & txtPeriodo.Text & "','T','S'"
                Set xRs = GetRecordset(cCONNECT, strSql1)
                
                strNameFile = "C:\LE" & strRuc & txtAno.Text & txtPeriodo.Text & "00050200001111.TXT"
                
                Open strNameFile For Output As #1
                Do While Not xRs.EOF
                    Plin xRs!Datos
                    xRs.MoveNext
                Loop
                xRs.Close
                Set xRs = Nothing
                Close #1
                Call MsgBox("Proceso terminó satisfactoriamente", vbInformation, "Generacion")
            End If
            
            If optLibroMayor.Value = True Then
                TITULO = optLibroMayor.Caption
                strSql1 = "exec CN_LIBROS_ELECTRONICOS_06_1_LIBRO_MAYOR '" & txtAno.Text & "','" & txtPeriodo.Text & "','T'"
                Set xRs = GetRecordset(cCONNECT, strSql1)
                
                strNameFile = "C:\LE" & strRuc & txtAno.Text & txtPeriodo.Text & "00060100001111.TXT"
                
                Open strNameFile For Output As #1
                Do While Not xRs.EOF
                    Plin xRs!Datos
                    xRs.MoveNext
                Loop
                xRs.Close
                Set xRs = Nothing
                Close #1
                Call MsgBox("Proceso terminó satisfactoriamente", vbInformation, "Generacion")
            End If
            
            If optRegistroCompras.Value = True Then
                TITULO = optRegistroCompras.Caption
                strSql1 = "exec CN_LIBROS_ELECTRONICOS_08_1_REGISTRO_DE_COMPRAS '" & txtAno.Text & "','" & txtPeriodo.Text & "','T'"
                Set xRs = GetRecordset(cCONNECT, strSql1)
                
                strNameFile = "C:\LE" & strRuc & txtAno.Text & txtPeriodo.Text & "00080100001111.TXT"
                
                Open strNameFile For Output As #1
                Do While Not xRs.EOF
                    Plin xRs!Datos
                    xRs.MoveNext
                Loop
                xRs.Close
                Set xRs = Nothing
                Close #1
                Call MsgBox("Proceso terminó satisfactoriamente", vbInformation, "Generacion")
            End If
            
            If optRegistroVentas.Value = True Then
                TITULO = optRegistroVentas.Caption
                strSql1 = "exec CN_LIBROS_ELECTRONICOS_14_1_Registro_Ventas '" & txtAno.Text & "','" & txtPeriodo.Text & "','T'"
                Set xRs = GetRecordset(cCONNECT, strSql1)
                
                strNameFile = "C:\LE" & strRuc & txtAno.Text & txtPeriodo.Text & "00140100001111.TXT"
                
                Open strNameFile For Output As #1
                Do While Not xRs.EOF
                    Plin xRs!Datos
                    xRs.MoveNext
                Loop
                xRs.Close
                Set xRs = Nothing
                Close #1
                Call MsgBox("Proceso terminó satisfactoriamente", vbInformation, "Generacion")
            End If
            
            
            'CN_LIBROS_ELECTRONICOS_08_1_REGISTRO_DE_COMPRAS
            
        Case "IMPRIMIR"
            If optLibroDiario.Value = True Then
                TITULO = optLibroDiario.Caption
                strSql1 = "exec CN_LIBROS_ELECTRONICOS_05_1_LIBRO_DIARIO '" & txtAno.Text & "','" & txtPeriodo.Text & "','T'"
                Set Rs = CargarRecordSetDesconectado(strSql1, cCONNECT)
                Call Frm_Toolbar.Reporte(TITULO, Rs)
            End If
            
            If optLibroDiarioSimp.Value = True Then
                TITULO = optLibroDiarioSimp.Caption
                strSql1 = "exec CN_LIBROS_ELECTRONICOS_05_1_LIBRO_DIARIO '" & txtAno.Text & "','" & txtPeriodo.Text & "','T','S'"
                Set Rs = CargarRecordSetDesconectado(strSql1, cCONNECT)
                Call Frm_Toolbar.Reporte(TITULO, Rs)
            End If
            
            If optLibroMayor.Value = True Then
                TITULO = optLibroMayor.Caption
                strSql1 = "exec CN_LIBROS_ELECTRONICOS_06_1_LIBRO_MAYOR '" & txtAno.Text & "','" & txtPeriodo.Text & "','T'"
                Set Rs = CargarRecordSetDesconectado(strSql1, cCONNECT)
                Call Frm_Toolbar.Reporte(TITULO, Rs)
            End If
            
            If optRegistroCompras.Value = True Then
                TITULO = optRegistroCompras.Caption
                strSql1 = "exec CN_LIBROS_ELECTRONICOS_08_1_REGISTRO_DE_COMPRAS '" & txtAno.Text & "','" & txtPeriodo.Text & "','T'"
                Set Rs = CargarRecordSetDesconectado(strSql1, cCONNECT)
                Call Frm_Toolbar.Reporte(TITULO, Rs)
            End If
            
            If optRegistroVentas.Value = True Then
                TITULO = optRegistroVentas.Caption
                strSql1 = "exec CN_LIBROS_ELECTRONICOS_14_1_Registro_Ventas '" & txtAno.Text & "','" & txtPeriodo.Text & "','T'"
                Set Rs = CargarRecordSetDesconectado(strSql1, cCONNECT)
                Call Frm_Toolbar.Reporte(TITULO, Rs)
            End If
            
            
        Case "SALIR"
            Unload Me
    End Select
    
    
    
End Sub


Private Sub txtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtPeriodo.SetFocus
    End If
End Sub


Private Sub txtPeriodo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt1.SetFocus
    End If
End Sub
