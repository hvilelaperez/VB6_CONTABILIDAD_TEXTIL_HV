VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmShowRegistroCostosDetalle 
   Caption         =   "Adicionar Documento"
   ClientHeight    =   6855
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12765
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6855
   ScaleWidth      =   12765
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TxtCos_Ajuste 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   11450
      MaxLength       =   14
      TabIndex        =   9
      Text            =   "0.00"
      Top             =   600
      Width           =   1200
   End
   Begin VB.TextBox TxtCos_Inicial 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   1560
      MaxLength       =   14
      TabIndex        =   1
      Text            =   "0.00"
      Top             =   620
      Width           =   1200
   End
   Begin VB.TextBox TxtCos_Final 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   8160
      MaxLength       =   14
      TabIndex        =   3
      Text            =   "0.00"
      Top             =   600
      Width           =   1200
   End
   Begin VB.TextBox TxtCos_Produccion 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0FFFF&
      Enabled         =   0   'False
      Height          =   285
      Left            =   4920
      MaxLength       =   14
      TabIndex        =   2
      Text            =   "0.00"
      Top             =   600
      Width           =   1200
   End
   Begin VB.TextBox TxtAno 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      MaxLength       =   4
      TabIndex        =   0
      Top             =   240
      Width           =   825
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   10350
      TabIndex        =   4
      Top             =   6050
      Width           =   2280
      _ExtentX        =   4022
      _ExtentY        =   1191
      Custom          =   $"frmShowRegistroCostosDetalle.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1100
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4635
      Left            =   100
      TabIndex        =   11
      Top             =   1080
      Width           =   12540
      _ExtentX        =   22119
      _ExtentY        =   8176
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
      ImagePicture1   =   "frmShowRegistroCostosDetalle.frx":0090
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmShowRegistroCostosDetalle.frx":03E2
      Column(2)       =   "frmShowRegistroCostosDetalle.frx":04AA
      Column(3)       =   "frmShowRegistroCostosDetalle.frx":054E
      Column(4)       =   "frmShowRegistroCostosDetalle.frx":05F2
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowRegistroCostosDetalle.frx":06CE
      FormatStyle(2)  =   "frmShowRegistroCostosDetalle.frx":0806
      FormatStyle(3)  =   "frmShowRegistroCostosDetalle.frx":08B6
      FormatStyle(4)  =   "frmShowRegistroCostosDetalle.frx":096A
      FormatStyle(5)  =   "frmShowRegistroCostosDetalle.frx":0A42
      FormatStyle(6)  =   "frmShowRegistroCostosDetalle.frx":0AFA
      FormatStyle(7)  =   "frmShowRegistroCostosDetalle.frx":0BDA
      FormatStyle(8)  =   "frmShowRegistroCostosDetalle.frx":1092
      ImageCount      =   1
      ImagePicture(1) =   "frmShowRegistroCostosDetalle.frx":14DE
      PrinterProperties=   "frmShowRegistroCostosDetalle.frx":1830
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   675
      Left            =   120
      TabIndex        =   12
      Top             =   6050
      Width           =   4560
      _ExtentX        =   8043
      _ExtentY        =   1191
      Custom          =   $"frmShowRegistroCostosDetalle.frx":1A08
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1100
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000006&
      X1              =   75
      X2              =   12680
      Y1              =   5880
      Y2              =   5880
   End
   Begin VB.Label Lbl1 
      AutoSize        =   -1  'True
      Caption         =   "Ajustes Diversos :"
      Height          =   195
      Index           =   1
      Left            =   9900
      TabIndex        =   10
      Top             =   630
      Width           =   1260
   End
   Begin VB.Label Lbl1 
      Caption         =   "Costo Inv. Inicial :"
      Height          =   255
      Index           =   2
      Left            =   100
      TabIndex        =   8
      Top             =   635
      Width           =   1335
   End
   Begin VB.Label Lbl1 
      AutoSize        =   -1  'True
      Caption         =   "Costo Inv. Final :"
      Height          =   195
      Index           =   4
      Left            =   6600
      TabIndex        =   7
      Top             =   630
      Width           =   1185
   End
   Begin VB.Label Lbl1 
      AutoSize        =   -1  'True
      Caption         =   "Año :"
      Height          =   195
      Index           =   0
      Left            =   105
      TabIndex        =   6
      Top             =   240
      Width           =   375
   End
   Begin VB.Label Lbl1 
      AutoSize        =   -1  'True
      Caption         =   "Costo Producción :"
      Height          =   195
      Index           =   3
      Left            =   3240
      TabIndex        =   5
      Top             =   630
      Width           =   1350
   End
End
Attribute VB_Name = "frmShowRegistroCostosDetalle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vAno As String
Public vAccion As String
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim strSQL As String

Private Sub Form_Activate()
    If vAccion = "I" And Len(vAno) = 0 Then
       FunctButt1.FunctionsUser = "GUARDAR\SALIR"
       FunctButt2.FunctionsUser = ""
    ElseIf vAccion = "I" And Len(vAno) > 0 Then
       FunctButt1.FunctionsUser = "GUARDAR\SALIR"
       FunctButt2.FunctionsUser = "ADICIONAR_DET\MODIFICAR_DET\ELIMINAR_DET\IMPRIMIR_DET"
       TxtAno.Text = vAno
    ElseIf vAccion = "U" Then
       FunctButt1.FunctionsUser = "GUARDAR\SALIR"
       FunctButt2.FunctionsUser = "ADICIONAR_DET\MODIFICAR_DET\ELIMINAR_DET\IMPRIMIR_DET"
       TxtAno.Text = vAno
    Else
       FunctButt1.FunctionsUser = "SALIR"
       FunctButt2.FunctionsUser = "IMPRIMIR_DET"
       TxtAno.Text = vAno
    End If
End Sub

Public Sub Actualiza_Costo_Produccion_Ano()
    If TxtAno.Enabled = False Then
        strSQL = "SELECT SUM((Cos_MatSum_Directo+Cos_ManObr_Directo+Cos_Otr_Directo+Gas_MatSum_Indirecto+Gas_ManObr_Indirecto+Gas_Otr_Indirecto+Inv_Inicial)-Inv_Final) " & _
                 "FROM Cn_Registro_Costos_Proceso_Mensual " & _
                 "WHERE ANO='" & TxtAno.Text & "'"
        TxtCos_Produccion.Text = DevuelveCampo(strSQL, cCONNECT)
    Else
        TxtCos_Produccion.Text = 0
    End If
    TxtCos_Produccion.Text = Format(TxtCos_Produccion, "#,##0.00")
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GUARDAR"
              
            If MsgBox("Esta seguro de Guardar el registro ??", vbQuestion + vbYesNo + vbDefaultButton2, "Aviso") = vbNo Then Exit Sub
            Call Grabar
        
        Case "SALIR"
            Unload Me
    End Select
End Sub
Private Sub Grabar()
On Error GoTo errx:
Dim sSQL As String

sSQL = "UP_MANT_CN_REGISTRO_COSTOS '$', '$', $, $, $, $, '$'"
sSQL = VBsprintf(sSQL, vAccion, vAno, CDbl(TxtCos_Inicial.Text), CDbl(TxtCos_Produccion.Text), CDbl(TxtCos_Final.Text), CDbl(TxtCos_Ajuste.Text), vusu)

ExecuteSQL cCONNECT, sSQL

MsgBox "Registro Almacenado Correctamente..", vbInformation, Me.Caption

Unload Me

Exit Sub
errx:
    errores err.Number
End Sub

Public Sub Buscar()
On Error GoTo dprDepurar

Dim sSQL As String

sSQL = "CN_CONSULTA_DETALLE_CN_RESGISTRO_COSTOS '" & vAno & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

Call FormatoGrilla
GridEX1.ContinuousScroll = True

Exit Sub

dprDepurar:
errores err.Number
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR_DET"
            Load frmShowRegistroCostosProceso
            frmShowRegistroCostosProceso.vAccion = "I"
            frmShowRegistroCostosProceso.vAno = TxtAno.Text
            frmShowRegistroCostosProceso.Caption = "Adicionar Registro de Costos"
            frmShowRegistroCostosProceso.Show vbModal
            Set frmShowRegistroCostosDetalle = Nothing
            Call Actualiza_Costo_Produccion_Ano
            Call Buscar
        Case "MODIFICAR_DET"
            Load frmShowRegistroCostosProceso
            frmShowRegistroCostosProceso.vAccion = "U"
            frmShowRegistroCostosProceso.vAno = TxtAno.Text
            frmShowRegistroCostosProceso.TxtCod_Periodo = GridEX1.Value(GridEX1.Columns("MES").Index)
            frmShowRegistroCostosProceso.TxtDes_Periodo = GridEX1.Value(GridEX1.Columns("MES_NOMBRE").Index)
            frmShowRegistroCostosProceso.TxtCod_Proceso = GridEX1.Value(GridEX1.Columns("COD_PROCESO").Index)
            frmShowRegistroCostosProceso.TxtDes_Proceso = GridEX1.Value(GridEX1.Columns("DES_PROCESO").Index)
            frmShowRegistroCostosProceso.TxtCos_MatSum_Directo = Format(GridEX1.Value(GridEX1.Columns("COS_MATSUM_DIRECTO").Index), "#,##0.00")
            frmShowRegistroCostosProceso.TxtCos_ManObr_Directo = Format(GridEX1.Value(GridEX1.Columns("COS_MANOBR_DIRECTO").Index), "#,##0.00")
            frmShowRegistroCostosProceso.TxtCos_Otr_Directo = Format(GridEX1.Value(GridEX1.Columns("COS_OTR_DIRECTO").Index), "#,##0.00")
            frmShowRegistroCostosProceso.TxtGas_MatSum_Indirecto = Format(GridEX1.Value(GridEX1.Columns("GAS_MATSUM_INDIRECTO").Index), "#,##0.00")
            frmShowRegistroCostosProceso.TxtGas_ManObr_Indirecto = Format(GridEX1.Value(GridEX1.Columns("GAS_MANOBR_INDIRECTO").Index), "#,##0.00")
            frmShowRegistroCostosProceso.TxtGas_Otr_Indirecto = Format(GridEX1.Value(GridEX1.Columns("GAS_OTR_INDIRECTO").Index), "#,##0.00")
            frmShowRegistroCostosProceso.TxtInv_Inicial = Format(GridEX1.Value(GridEX1.Columns("INV_INICIAL").Index), "#,##0.00")
            frmShowRegistroCostosProceso.TxtInv_Final = Format(GridEX1.Value(GridEX1.Columns("INV_FINAL").Index), "#,##0.00")
            
            frmShowRegistroCostosProceso.TxtCod_Periodo.Enabled = False
            frmShowRegistroCostosProceso.TxtDes_Periodo.Enabled = False
            frmShowRegistroCostosProceso.TxtCod_Proceso.Enabled = False
            frmShowRegistroCostosProceso.TxtDes_Proceso.Enabled = False
            
            frmShowRegistroCostosProceso.Caption = "Modificar Registro de Costos"
            frmShowRegistroCostosProceso.Show vbModal
            Set frmShowRegistroCostosProceso = Nothing
            Call Actualiza_Costo_Produccion_Ano
            Call Buscar
        Case "ELIMINAR_DET"
            If GridEX1.RowCount = 0 Then Exit Sub
            
            If MsgBox("Esta seguro de Eliminar el registro ??", vbQuestion + vbYesNo + vbDefaultButton2, "Aviso") = vbNo Then Exit Sub
            Call Eliminar

        Case "IMPRIMIR_DET"
            If GridEX1.RowCount = 0 Then Exit Sub
            Call Reporte
    End Select
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Len(TxtAno) = 4 Then
    
        strSQL = "SELECT Ano FROM CN_Periodos_Trabajo WHERE Ano = '" & TxtAno.Text & "'"
        If Len(Trim(DevuelveCampo(strSQL, cCONNECT))) = 0 Then
            MsgBox "El Periodo de Trabajo Ingresado NO Existe..", vbExclamation, Me.Caption
            Exit Sub
        End If
    
        strSQL = "SELECT Ano FROM Cn_Registro_Costos WHERE Ano = '" & TxtAno.Text & "'"
        If Len(Trim(DevuelveCampo(strSQL, cCONNECT))) > 0 Then
            MsgBox "El Periodo Ingresado ya Existe..", vbExclamation, Me.Caption
            Exit Sub
        End If
        vAno = TxtAno.Text
        TxtAno.Enabled = False
        FunctButt2.FunctionsUser = "ADICIONAR_DET\MODIFICAR_DET\ELIMINAR_DET\IMPRIMIR"
        TxtCos_Inicial.SelStart = 0: TxtCos_Inicial.SelLength = 50: TxtCos_Inicial.SetFocus
    Else
        Call SoloNumeros(TxtAno, KeyAscii, False)
    End If
End Sub

Private Sub TxtCos_Ajuste_GotFocus()
    TxtCos_Ajuste.Text = Format(TxtCos_Ajuste.Text, "###0.00")
End Sub
Private Sub TxtCos_Ajuste_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Len(TxtCos_Ajuste) > 0 Then
        GridEX1.Row = 1
        GridEX1.SetFocus
    Else
        If KeyAscii <> 45 Then
        Call SoloNumeros(TxtCos_Ajuste, KeyAscii, True, 2)
        End If
    End If
End Sub
Private Sub TxtCos_Ajuste_LostFocus()
    TxtCos_Ajuste.Text = Format(TxtCos_Ajuste.Text, "#,##0.00")
End Sub

Private Sub TxtCos_Final_GotFocus()
    TxtCos_Final.Text = Format(TxtCos_Final.Text, "###0.00")
End Sub
Private Sub TxtCos_Final_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Len(TxtCos_Final) > 0 Then
        TxtCos_Ajuste.SelStart = 0: TxtCos_Ajuste.SelLength = 50: TxtCos_Ajuste.SetFocus
    Else
        Call SoloNumeros(TxtCos_Final, KeyAscii, True, 2)
    End If
End Sub
Private Sub TxtCos_Final_LostFocus()
    TxtCos_Final.Text = Format(TxtCos_Final.Text, "#,##0.00")
End Sub

Private Sub TxtCos_Inicial_GotFocus()
    TxtCos_Inicial.Text = Format(TxtCos_Inicial.Text, "###0.00")
End Sub
Private Sub TxtCos_Inicial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Len(TxtCos_Inicial) > 0 Then
        TxtCos_Final.SelStart = 0: TxtCos_Final.SelLength = 50: TxtCos_Final.SetFocus
    
        'TxtCos_Produccion.SelStart = 0: TxtCos_Produccion.SelLength = 50: TxtCos_Produccion.SetFocus
    Else
        Call SoloNumeros(TxtCos_Inicial, KeyAscii, True, 2)
    End If
End Sub
Private Sub TxtCos_Inicial_LostFocus()
    TxtCos_Inicial.Text = Format(TxtCos_Inicial.Text, "#,##0.00")
End Sub

Private Sub TxtCos_Produccion_GotFocus()
    TxtCos_Produccion.Text = Format(TxtCos_Produccion.Text, "###0.00")
End Sub
Private Sub TxtCos_Produccion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Len(TxtCos_Produccion) > 0 Then
        TxtCos_Final.SelStart = 0: TxtCos_Final.SelLength = 50: TxtCos_Final.SetFocus
    Else
        Call SoloNumeros(TxtCos_Produccion, KeyAscii, True, 2)
    End If
End Sub
Private Sub TxtCos_Produccion_LostFocus()
    TxtCos_Produccion.Text = Format(TxtCos_Produccion.Text, "#,##0.00")
End Sub
Private Sub FormatoGrilla()
With GridEX1

    .Columns("Ano").Width = 0
    .Columns("MES").Width = 800
    .Columns("MES_NOMBRE").Width = 0
    .Columns("COD_PROCESO").Width = 0
    .Columns("DES_PROCESO").Width = 2000
    
    .Columns("COS_MATSUM_DIRECTO").Width = 2000
    .Columns("COS_MANOBR_DIRECTO").Width = 1800
    .Columns("COS_OTR_DIRECTO").Width = 1800
    
    .Columns("GAS_MATSUM_INDIRECTO").Width = 2000
    .Columns("GAS_MANOBR_INDIRECTO").Width = 1800
    .Columns("GAS_OTR_INDIRECTO").Width = 1800
    
    .Columns("INV_INICIAL").Width = 1200
    .Columns("INV_FINAL").Width = 1200
    
    .Columns("COD_AGRUPAMIENTOCOSTO").Width = 0
    .Columns("DES_AGRUPAMIENTOCOSTO").Width = 3000
    
    .Columns("MES").Caption = "Periodo"
    .Columns("DES_PROCESO").Caption = "Proceso"
    
    .Columns("COS_MATSUM_DIRECTO").Caption = "Costos Mat. y Sum. Directos"
    .Columns("COS_MANOBR_DIRECTO").Caption = "Costos Man.Obr. Directos"
    .Columns("COS_OTR_DIRECTO").Caption = "Otros Costos Directos"
    
    .Columns("GAS_MATSUM_INDIRECTO").Caption = "Gastos Mat. y Sum. Indirectos"
    .Columns("GAS_MANOBR_INDIRECTO").Caption = "Gastos Man.Obr. Indirectos"
    .Columns("GAS_OTR_INDIRECTO").Caption = "Otros Gastos Indirectos"
    
    .Columns("INV_INICIAL").Caption = "Inv. Inicial"
    .Columns("INV_FINAL").Caption = "Inv. Final"
    
    .Columns("DES_AGRUPAMIENTOCOSTO").Caption = "Agrupamiento"
    
    .Columns("MES").HeaderAlignment = jgexAlignCenter
    .Columns("DES_PROCESO").HeaderAlignment = jgexAlignCenter
    .Columns("DES_AGRUPAMIENTOCOSTO").HeaderAlignment = jgexAlignCenter

    .Columns("MES").TextAlignment = jgexAlignCenter
       
    .Columns("COS_MATSUM_DIRECTO").Format = "#,##0.00"
    .Columns("COS_MANOBR_DIRECTO").Format = "#,##0.00"
    .Columns("COS_OTR_DIRECTO").Format = "#,##0.00"

    .Columns("GAS_MATSUM_INDIRECTO").Format = "#,##0.00"
    .Columns("GAS_MANOBR_INDIRECTO").Format = "#,##0.00"
    .Columns("GAS_OTR_INDIRECTO").Format = "#,##0.00"

    .Columns("INV_INICIAL").Format = "#,##0.00"
    .Columns("INV_FINAL").Format = "#,##0.00"
End With
End Sub
Private Sub Eliminar()
On Error GoTo errx:
Dim sSQL As String

sSQL = "UP_MANT_CN_REGISTRO_COSTOS_PROCESO_MENSUAL '$','$','$', '$', $, $, $, $, $, $, $, $, '$'"
sSQL = VBsprintf(sSQL, "D", GridEX1.Value(GridEX1.Columns("ANO").Index), GridEX1.Value(GridEX1.Columns("MES").Index), GridEX1.Value(GridEX1.Columns("COD_PROCESO").Index), 0, 0, 0, 0, 0, 0, 0, 0, vusu)

ExecuteSQL cCONNECT, sSQL

MsgBox "Registro Eliminado Correctamente..", vbInformation, Me.Caption
Call Actualiza_Costo_Produccion_Ano
Call Buscar

Exit Sub
errx:
    errores err.Number
End Sub

Private Sub Reporte()
On Error GoTo hand
Dim oo As Object
Dim Ruta As String
Dim rsExportar As ADODB.Recordset

    strSQL = "CN_CONSULTA_DETALLE_CN_RESGISTRO_COSTOS '" & vAno & "'"
    Set rsExportar = CargarRecordSetDesconectado(strSQL, cCONNECT)
     
    Ruta = App.Path & "\RptLista.xlt"
    Screen.MousePointer = 11
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", Me.Caption, rsExportar, vemp
    Set oo = Nothing
    Screen.MousePointer = 0
Exit Sub
hand:
    Screen.MousePointer = 0
    ErrorHandler err, "Reporte"
    Set oo = Nothing
End Sub
