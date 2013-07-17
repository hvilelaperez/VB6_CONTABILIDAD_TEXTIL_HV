VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmCancelaciónMasivaDet 
   Caption         =   "Movimientos Contables"
   ClientHeight    =   7485
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   10515
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7485
   ScaleWidth      =   10515
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt acbOkCancel 
      Height          =   480
      Left            =   4155
      TabIndex        =   0
      Top             =   6945
      Width           =   2130
      _ExtentX        =   3757
      _ExtentY        =   847
      Custom          =   $"FrmCancelaciónMasivaDet.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   450
      ControlSeparator=   80
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6840
      Left            =   30
      TabIndex        =   1
      Top             =   30
      Width           =   10470
      _ExtentX        =   18468
      _ExtentY        =   12065
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      HoldSortSettings=   -1  'True
      DefaultGroupMode=   1
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      GroupByBoxVisible=   0   'False
      DataMode        =   1
      HeaderFontName  =   "Verdana"
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmCancelaciónMasivaDet.frx":009E
      Column(2)       =   "FrmCancelaciónMasivaDet.frx":0166
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmCancelaciónMasivaDet.frx":020A
      FormatStyle(2)  =   "FrmCancelaciónMasivaDet.frx":0342
      FormatStyle(3)  =   "FrmCancelaciónMasivaDet.frx":03F2
      FormatStyle(4)  =   "FrmCancelaciónMasivaDet.frx":04A6
      FormatStyle(5)  =   "FrmCancelaciónMasivaDet.frx":057E
      FormatStyle(6)  =   "FrmCancelaciónMasivaDet.frx":0636
      FormatStyle(7)  =   "FrmCancelaciónMasivaDet.frx":0716
      FormatStyle(8)  =   "FrmCancelaciónMasivaDet.frx":07C2
      ImageCount      =   0
      PrinterProperties=   "FrmCancelaciónMasivaDet.frx":0872
   End
End
Attribute VB_Name = "FrmCancelaciónMasivaDet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sTipoDoc As String
Public strSQL As String
Public sCod_TipoDiario As String
Public dNum_Transaccion As Long
Public dNum_Registro As Long
Public sAno As String
Public sPeriodo As String
Public sFec_Comprob As String
Public dTipo_Cambio As Double
Public dTipo_Cambio_Otros As Double
Public sCod_Moneda As String
Public sNum_Ruc As String
Public sCodTipAnex As String
Public sCodAnxo As String
Public sGlosa As String

Private Sub Form_Load()
    Call MOSTRAR
End Sub

Sub MOSTRAR()
    Dim Opcion As String
    
On Error GoTo Fin
    strSQL = "CN_MUESTRA_CTA_CTE_LETRAS '" & sCodTipAnex & "','" & sCodAnxo & "','" & sTipoDoc & "'"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    CONFIGURA_GRILLA
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub CONFIGURA_GRILLA()
    GridEX1.Columns("Sel").ColumnType = jgexCheckBox
    GridEX1.Columns("Sel").EditType = jgexEditCheckBox
    GridEX1.Columns("Sel").Width = 500
    
    GridEX1.Columns("ser_docum").Width = 1200
    GridEX1.Columns("ser_docum").Caption = "Serie"
    
    GridEX1.Columns("num_docum").Width = 1200
    GridEX1.Columns("num_docum").Caption = "Número"
    
    GridEX1.Columns("ano_registro").Width = 1200
    GridEX1.Columns("ano_registro").Caption = "Año"
    
    GridEX1.Columns("mes_registro").Width = 1200
    GridEX1.Columns("mes_registro").Caption = "Mes"
    
    GridEX1.Columns("Importe_Total").Width = 2000
    GridEX1.Columns("Importe_Total").Caption = "Imp. Total"
    
    GridEX1.Columns("Importe_Pendiente").Width = 2000
    GridEX1.Columns("Importe_Pendiente").Caption = "Imp. Pendiente"
    
    GridEX1.Columns("COD_MONEDA").Width = 1200
    GridEX1.Columns("COD_MONEDA").Caption = "Cod. Moneda"
    
    GridEX1.Columns("NOM_MONEDA").Width = 2000
    GridEX1.Columns("NOM_MONEDA").Caption = "Moneda"
    
    GridEX1.Columns("NUM_CORRE").Width = 1500
    GridEX1.Columns("NUM_CORRE").Caption = "Num_Corre"
    GridEX1.Columns("NUM_CORRE").Visible = False
    
    GridEX1.Columns("FEC_REGISTRO").Width = 1200
    GridEX1.Columns("FEC_REGISTRO").Caption = "Fecha Reg."
    
    GridEX1.Columns("FEC_DOCUMENTO").Width = 1200
    GridEX1.Columns("FEC_DOCUMENTO").Caption = "Fecha Doc."
    
    GridEX1.Columns("Cod_TipDoc").Visible = False
    GridEX1.Columns("des_tipdoc").Visible = False
        
End Sub

Private Sub acbOkCancel_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim sSQL As String
    Dim sCod_TipAnex As String
    Dim sCod_Anxo As String
    Dim sCuenta As String
    Dim sCod_tipdoc As String
    Dim sFlg_DebeHaber As String
    Dim dImporte_Soles As Double
    Dim dImporte_dolares As Double
    Dim dImporte_Otros As Double
    Dim dImporteDebeSol As Double
    Dim dImporteHaberSol As Double
    Dim dImporteDebeDol As Double
    Dim dImporteHaberDol As Double
    Dim oRs As New ADODB.Recordset
    Dim RsD As New ADODB.Recordset
    
    Select Case ActionName
        Case "ACEPTAR"

            GridEX1.Update
            Set oRs = GridEX1.ADORecordset
            
            oRs.MoveFirst
            Do While Not oRs.EOF
                If oRs!SEL <> 0 Then
                    
                    '''''HABER
                    If oRs!cod_moneda = "SOL" Then
                        sCuenta = "12330001"
                        dImporte_Soles = oRs!Importe_Pendiente
                        dImporte_dolares = Round(oRs!Importe_Pendiente / dTipo_Cambio, 2)
                        dImporte_Otros = Round(oRs!Importe_Pendiente * dTipo_Cambio_Otros, 2)
                    Else
                        sCuenta = "12330002"
                        dImporte_Soles = Round(oRs!Importe_Pendiente * dTipo_Cambio, 2)
                        dImporte_dolares = oRs!Importe_Pendiente
                        dImporte_Otros = Round(oRs!Importe_Pendiente * dTipo_Cambio_Otros, 2)
                    End If
                                        
                    sCod_tipdoc = "81"
                    sFlg_DebeHaber = "H"
            
                    '            exec CN_MOVIMIENTO_Detalle_MAN 'I', 1289427 , '44','2022','04',25 ,0,'12330002','81','001 ','801118  ','20545692032','C','9781', 'H',57570,15000,17085,'USD',3.838,'VN','000000152823','','GVIDALON','PRXWIND322','CANCELACION DE LETRAS ACADAMI','','','',1.139, 'USD','C','S','S', 0
                    sSQL = "CN_MOVIMIENTO_DETALLE_MAN '$', $ , '$','$','$',$ ,$,'$','$','$','$','$','$','$'," & _
                        " '$',$,$,$,'$',$,'$','$','$','$','$','$','$','$','$',$, '$','C','S','S', 0 "
                    
                    sSQL = VBsprintf(sSQL, "I", dNum_Transaccion, sCod_TipoDiario, sAno, sPeriodo, _
                        dNum_Registro, 0, sCuenta, sCod_tipdoc, oRs!ser_docum, oRs!num_docum, _
                        sNum_Ruc, sCodTipAnex, sCodAnxo, sFlg_DebeHaber, dImporte_Soles, dImporte_dolares, dImporte_Otros, oRs!cod_moneda, _
                        dTipo_Cambio, "VN", oRs!Num_Corre, "", vusu, ComputerName(), sGlosa, _
                        "", "", "", dTipo_Cambio_Otros, oRs!cod_moneda)
                    
                    ExecuteCommandSQL cCONNECT, sSQL
                    
                    '''''DEBE
                    strSQL = "SELECT * FROM CN_Movimiento_Detalle WHERE COD_TIPDOC = '" & sCod_tipdoc & "' AND NUM_DOCUM = '" & oRs!num_docum & "' AND Cod_CtaCont = '" & sCuenta & "'"
                    Set RsD = CargarRecordSetDesconectado(strSQL, cCONNECT)
                    Do While Not RsD.EOF
                        sCod_tipdoc = "LE"
                        sFlg_DebeHaber = "D"
                        
                        If RsD!Cod_Moneda_Asociada = "SOL" Then
                            sCuenta = "45490001"
                            If RsD!Flg_DebeHaber = "D" Then
                                dImporte_Soles = RsD!Imp_Debe_Soles
                                dImporte_dolares = Round(RsD!Imp_Debe_Soles / dTipo_Cambio, 2)
                                dImporte_Otros = Round(RsD!Imp_Debe_Soles * dTipo_Cambio_Otros, 2)
                            Else
                                dImporte_Soles = RsD!Imp_Haber_Soles
                                dImporte_dolares = Round(RsD!Imp_Haber_Soles / dTipo_Cambio, 2)
                                dImporte_Otros = Round(RsD!Imp_Haber_Soles * dTipo_Cambio_Otros, 2)
                            End If
                        Else
                            sCuenta = "45490002"
                            If RsD!Flg_DebeHaber = "D" Then
                                dImporte_Soles = Round(RsD!Imp_Debe_Dolares * dTipo_Cambio, 2)
                                dImporte_dolares = RsD!Imp_Debe_Dolares
                                dImporte_Otros = Round(RsD!Imp_Debe_Dolares * dTipo_Cambio_Otros, 2)
                            Else
                                dImporte_Soles = Round(RsD!Imp_Haber_Dolares * dTipo_Cambio, 2)
                                dImporte_dolares = RsD!Imp_Haber_Dolares
                                dImporte_Otros = Round(RsD!Imp_Haber_Dolares * dTipo_Cambio_Otros, 2)
                            End If
                        End If
                        
                        sNum_Ruc = DevuelveCampo("SELECT Analisis FROM CN_Movimiento_Detalle WHERE COD_TIPDOC = '" & sCod_tipdoc & "' AND Cod_TipoOri = 'FI' AND NUM_DOCUM = '" & oRs!num_docum & "' AND Cod_CtaCont = '" & sCuenta & "'", cCONNECT)
                        sCod_TipAnex = DevuelveCampo("SELECT Cod_TipAnex FROM CN_Movimiento_Detalle WHERE COD_TIPDOC = '" & sCod_tipdoc & "' AND Cod_TipoOri = 'FI' AND NUM_DOCUM = '" & oRs!num_docum & "' AND Cod_CtaCont = '" & sCuenta & "'", cCONNECT)
                        sCod_Anxo = DevuelveCampo("SELECT Cod_Anxo FROM CN_Movimiento_Detalle WHERE COD_TIPDOC = '" & sCod_tipdoc & "' AND Cod_TipoOri = 'FI' AND NUM_DOCUM = '" & oRs!num_docum & "' AND Cod_CtaCont = '" & sCuenta & "'", cCONNECT)
                        
                        '            exec CN_MOVIMIENTO_Detalle_MAN 'I', 1289427 , '44','2022','04',25 ,0,'45490002','LE','','801118','20100047218','B','0014', 'D',57570,15000,17085,'USD',3.838,'','','','GVIDALON','PRXWIND322','CANCELACION DE LETRAS ACADAMI','','','',1.139, 'USD','C','S','S', 0
                        sSQL = "CN_MOVIMIENTO_DETALLE_MAN '$', $ , '$','$','$',$ ,$,'$','$','$','$','$','$','$'," & _
                            " '$',$,$,$,'$',$,'$','$','$','$','$','$','$','$','$',$, '$','C','S','S', 0 "
                        
                        sSQL = VBsprintf(sSQL, "I", dNum_Transaccion, sCod_TipoDiario, sAno, sPeriodo, _
                            dNum_Registro, 0, sCuenta, sCod_tipdoc, "", oRs!num_docum, _
                            sNum_Ruc, sCod_TipAnex, sCod_Anxo, sFlg_DebeHaber, dImporte_Soles, dImporte_dolares, dImporte_Otros, RsD!Cod_Moneda_Asociada, _
                            dTipo_Cambio, "", "", "", vusu, ComputerName(), sGlosa, _
                            "", "", "", dTipo_Cambio_Otros, oRs!cod_moneda)
                        
                        ExecuteCommandSQL cCONNECT, sSQL
                        
                        RsD.MoveNext
                    Loop
                End If
                
                oRs.MoveNext
            Loop

            Set RsD = Nothing
            Set oRs = Nothing
            
            '''''AJUSTE
            dImporteDebeSol = Trim(DevuelveCampo("SELECT Imp_Debe_Soles FROM CN_Movimiento WHERE Num_Transaccion = " & dNum_Transaccion & "", cCONNECT))
            dImporteHaberSol = Trim(DevuelveCampo("SELECT Imp_Haber_Soles FROM CN_Movimiento WHERE Num_Transaccion = " & dNum_Transaccion & "", cCONNECT))
            dImporteDebeDol = Trim(DevuelveCampo("SELECT Imp_Debe_Dolares FROM CN_Movimiento WHERE Num_Transaccion = " & dNum_Transaccion & "", cCONNECT))
            dImporteHaberDol = Trim(DevuelveCampo("SELECT Imp_Haber_Dolares FROM CN_Movimiento WHERE Num_Transaccion = " & dNum_Transaccion & "", cCONNECT))
            
            If (dImporteDebeSol - dImporteHaberSol) <> 0 Or (dImporteDebeDol - dImporteHaberDol) <> 0 Then
                If sCod_Moneda = "SOL" Then
                    If dImporteHaberSol > dImporteDebeSol Then
                        dImporte_Soles = Round((dImporteHaberSol - dImporteDebeSol), 2)
                        dImporte_dolares = Round((dImporteHaberSol - dImporteDebeSol) / dTipo_Cambio, 2)
                        dImporte_Otros = Round((dImporteHaberSol - dImporteDebeSol) * dTipo_Cambio_Otros, 2)
                        sFlg_DebeHaber = "D"
                        sCuenta = "97610001"
                    Else
                        dImporte_Soles = Round((dImporteDebeSol - dImporteHaberSol), 2)
                        dImporte_dolares = Round((dImporteDebeSol - dImporteHaberSol) / dTipo_Cambio, 2)
                        dImporte_Otros = Round((dImporteDebeSol - dImporteHaberSol) * dTipo_Cambio_Otros, 2)
                        sFlg_DebeHaber = "H"
                        sCuenta = "77600100"
                    End If
                Else
                    If dImporteHaberDol > dImporteDebeDol Then
                        dImporte_Soles = Round((dImporteHaberDol - dImporteDebeDol) * dTipo_Cambio, 2)
                        dImporte_dolares = Round((dImporteHaberDol - dImporteDebeDol), 2)
                        dImporte_Otros = Round((dImporteHaberDol - dImporteDebeDol) * dTipo_Cambio_Otros, 2)
                        sFlg_DebeHaber = "D"
                        sCuenta = "97610001"
                    Else
                        dImporte_Soles = Round((dImporteDebeDol - dImporteHaberDol) * dTipo_Cambio, 2)
                        dImporte_dolares = Round((dImporteDebeDol - dImporteHaberDol), 2)
                        dImporte_Otros = Round((dImporteDebeDol - dImporteHaberDol) * dTipo_Cambio_Otros, 2)
                        sFlg_DebeHaber = "H"
                        sCuenta = "77600100"
                    End If
                End If
                    
                sCod_tipdoc = "OT"
                sCod_TipAnex = "P"
                sCod_Anxo = ""
                
                sSQL = "CN_MOVIMIENTO_DETALLE_MAN '$', $ , '$','$','$',$ ,$,'$','$','$','$','$','$','$'," & _
                    " '$',$,$,$,'$',$,'$','$','$','$','$','$','$','$','$',$, '$','C','S','S', 0 "
                
                sSQL = VBsprintf(sSQL, "I", dNum_Transaccion, sCod_TipoDiario, sAno, sPeriodo, _
                    dNum_Registro, 0, sCuenta, sCod_tipdoc, "", "", _
                    "", sCod_TipAnex, sCod_Anxo, sFlg_DebeHaber, dImporte_Soles, dImporte_dolares, dImporte_Otros, sCod_Moneda, _
                    dTipo_Cambio, "", "", "", vusu, ComputerName(), sGlosa, _
                    "", "", "", dTipo_Cambio_Otros, sCod_Moneda)
                
                ExecuteCommandSQL cCONNECT, sSQL
            End If
            
            FrmCancelaciónMasiva.BUSCAR
            FrmCancelaciónMasiva.LimpiaDatos
            
            Unload Me
                    
        Case "CANCELAR"
            Unload Me
    End Select
End Sub



