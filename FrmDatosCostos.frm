VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmDatosCostos 
   Caption         =   "% Distribucion de Gastos Generales"
   ClientHeight    =   5400
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8145
   LinkTopic       =   "Form1"
   ScaleHeight     =   5400
   ScaleWidth      =   8145
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2760
      TabIndex        =   1
      Top             =   4800
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmDatosCostos.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX gexDatos 
      Height          =   4725
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8115
      _ExtentX        =   14314
      _ExtentY        =   8334
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      ContScroll      =   -1  'True
      AllowColumnDrag =   0   'False
      GroupByBoxVisible=   0   'False
      BackColorGBBox  =   -2147483643
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "FrmDatosCostos.frx":009F
      FormatStyle(2)  =   "FrmDatosCostos.frx":01D7
      FormatStyle(3)  =   "FrmDatosCostos.frx":0287
      FormatStyle(4)  =   "FrmDatosCostos.frx":033B
      FormatStyle(5)  =   "FrmDatosCostos.frx":0413
      FormatStyle(6)  =   "FrmDatosCostos.frx":04CB
      FormatStyle(7)  =   "FrmDatosCostos.frx":05AB
      ImageCount      =   0
      PrinterProperties=   "FrmDatosCostos.frx":05CB
   End
End
Attribute VB_Name = "FrmDatosCostos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strAnio As String, strCuenta_conta As String
Dim strSQL As String

Sub carga_grid()
On Error GoTo ErrCargaGrid
    Dim vBookmark As Variant
    vBookmark = gexDatos.Row
    strSQL = "cn_muestra_datos_distribucion_costos_plan_contable_01 '" & strAnio & "','" & strCuenta_conta & "'"
    Set gexDatos.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    gexDatos.Row = vBookmark
    ConfigGrid
    Exit Sub
ErrCargaGrid:
ErrorHandler err, "Carga_Grid"
End Sub






Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim rstAux As ADODB.Recordset
    
        gexDatos.Update
        Set rstAux = Me.gexDatos.ADORecordset.Clone
        If rstAux.RecordCount > 0 Then rstAux.MoveFirst
        Select Case ActionName
        Case "ACTUALIZAR"
        Do Until rstAux.EOF
            If CBool(rstAux!Sel) Then
                    strSQL = "EXEC cn_actualiza_datos_distribucion_costos_plan_contable_01 '" & strAnio & "', '" & Me.strCuenta_conta & "','" & _
                             "S'," & Trim(gexDatos.Value(gexDatos.Columns("porc_distr_gastos_administrativos").Index)) & "," & _
                            Trim(gexDatos.Value(gexDatos.Columns("porc_distr_gastos_produccion").Index)) & "," & Trim(gexDatos.Value(gexDatos.Columns("porc_distr_gastos_ventas").Index))
                    ExecuteSQL cCONNECT, strSQL
                    MsgBox "Dato Actualizado. Correctamente", vbInformation
            End If
            rstAux.MoveNext
        Loop
        Case "CANCELAR"
            Unload Me
        End Select
        rstAux.Close: Set rstAux = Nothing
        
End Sub


Private Sub ConfigGrid()
Dim iCol As Integer
    
    gexDatos.Columns("Sel").Width = 450
    gexDatos.Columns("porc_distr_gastos_administrativos").Width = 2400
    gexDatos.Columns("porc_distr_gastos_produccion").Width = 2400
    gexDatos.Columns("porc_distr_gastos_ventas").Width = 2400
    gexDatos.Columns("Incluido_Costos_Gerenciales_Generales").Width = 450
    gexDatos.Columns("Incluido_Costos_Gerenciales_Generales").Visible = False
    
    gexDatos.Columns("Sel").Caption = "Sel"
    gexDatos.Columns("porc_distr_gastos_administrativos").Caption = "Administrativos."
    gexDatos.Columns("porc_distr_gastos_produccion").Caption = "Produccion"
    gexDatos.Columns("porc_distr_gastos_ventas").Caption = "Ventas"
    
    gexDatos.Columns("Sel").ColumnType = jgexCheckBox
'    For iCol = 1 To gexDatos.Columns.Count
'        If gexDatos.Columns(iCol).Key <> "Sel" Then gexDatos.Columns(iCol).EditType = jgexEditNone
'    Next iCol
    
End Sub


Private Sub gexDatos_Click()
Dim ColIndex As Long
Dim flgGerencia As String

 If gexDatos.RowCount > 0 Then
    ColIndex = Me.gexDatos.Col
    flgGerencia = Trim(gexDatos.Value(gexDatos.Columns("Sel").Index))
        If ColIndex = 1 And flgGerencia = "0" Then
        strSQL = "EXEC cn_actualiza_datos_distribucion_costos_plan_contable_01 '" & strAnio & "', '" & Me.strCuenta_conta & "','" & _
                             "N'," & Trim(gexDatos.Value(gexDatos.Columns("porc_distr_gastos_administrativos").Index)) & "," & _
                            Trim(gexDatos.Value(gexDatos.Columns("porc_distr_gastos_produccion").Index)) & "," & Trim(gexDatos.Value(gexDatos.Columns("porc_distr_gastos_ventas").Index))
                    ExecuteSQL cCONNECT, strSQL
        MsgBox "Dato Actualizado. Correctamente", vbInformation
        'MsgBox "Celda Corecta:  " & ColIndex & "  valor:  " & flgGerencia
        End If

End If

End Sub


