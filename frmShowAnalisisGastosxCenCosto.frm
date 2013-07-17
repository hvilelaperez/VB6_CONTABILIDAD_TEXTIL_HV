VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmShowAnalisisGastosxCenCosto 
   Caption         =   "Análisis de Gastos de Fabricación"
   ClientHeight    =   9270
   ClientLeft      =   705
   ClientTop       =   450
   ClientWidth     =   12165
   LinkTopic       =   "Form1"
   ScaleHeight     =   9270
   ScaleWidth      =   12165
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame1 
      Caption         =   "Argumentos de Búsqueda"
      Height          =   1740
      Left            =   45
      TabIndex        =   0
      Top             =   30
      Width           =   10710
      Begin VB.TextBox txtDigitos 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1800
         MaxLength       =   4
         TabIndex        =   19
         Top             =   1260
         Width           =   540
      End
      Begin VB.TextBox txtCuenta 
         Height          =   285
         Left            =   1800
         TabIndex        =   16
         Top             =   945
         Width           =   1185
      End
      Begin VB.TextBox txtDes_Cuenta 
         Height          =   285
         Left            =   3060
         TabIndex        =   15
         Top             =   945
         Width           =   5340
      End
      Begin VB.TextBox txtPeriodo_Final 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   4215
         MaxLength       =   2
         TabIndex        =   13
         Top             =   240
         Width           =   360
      End
      Begin VB.TextBox txtCod_CenCosto 
         Height          =   285
         Left            =   1800
         TabIndex        =   6
         Top             =   585
         Width           =   1185
      End
      Begin VB.TextBox txtDes_CenCosto 
         Height          =   285
         Left            =   3060
         TabIndex        =   5
         Top             =   585
         Width           =   5355
      End
      Begin VB.TextBox txtPeriodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2430
         MaxLength       =   2
         TabIndex        =   4
         Top             =   240
         Width           =   360
      End
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1815
         MaxLength       =   4
         TabIndex        =   3
         Top             =   240
         Width           =   540
      End
      Begin VB.TextBox txtNom_Moneda 
         Height          =   285
         Left            =   6345
         TabIndex        =   2
         Top             =   225
         Width           =   1680
      End
      Begin VB.TextBox txtCod_Moneda 
         Height          =   285
         Left            =   5625
         TabIndex        =   1
         Top             =   225
         Width           =   615
      End
      Begin FunctionsButtons.FunctButt funcBuscar 
         Height          =   480
         Left            =   9240
         TabIndex        =   7
         Top             =   285
         Width           =   1050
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
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Nivel De Digitos"
         Height          =   195
         Left            =   120
         TabIndex        =   18
         Top             =   1320
         Width           =   1140
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta (Opcional)"
         Height          =   195
         Left            =   120
         TabIndex        =   17
         Top             =   990
         Width           =   1275
      End
      Begin VB.Label Label3 
         Caption         =   "Período Final:"
         Height          =   210
         Left            =   3120
         TabIndex        =   14
         Tag             =   "Document Type"
         Top             =   270
         Width           =   1095
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Centro Costos"
         Height          =   195
         Left            =   120
         TabIndex        =   10
         Top             =   630
         Width           =   990
      End
      Begin VB.Label Label1 
         Caption         =   "Año / Período Inicial :"
         Height          =   210
         Left            =   120
         TabIndex        =   9
         Tag             =   "Document Type"
         Top             =   270
         Width           =   1890
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Moneda"
         Height          =   195
         Left            =   4965
         TabIndex        =   8
         Top             =   255
         Width           =   585
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6555
      Left            =   30
      TabIndex        =   11
      Top             =   1845
      Width           =   10710
      _ExtentX        =   18891
      _ExtentY        =   11562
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
      ImagePicture1   =   "frmShowAnalisisGastosxCenCosto.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmShowAnalisisGastosxCenCosto.frx":0352
      Column(2)       =   "frmShowAnalisisGastosxCenCosto.frx":041A
      Column(3)       =   "frmShowAnalisisGastosxCenCosto.frx":04BE
      Column(4)       =   "frmShowAnalisisGastosxCenCosto.frx":0562
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowAnalisisGastosxCenCosto.frx":063E
      FormatStyle(2)  =   "frmShowAnalisisGastosxCenCosto.frx":0776
      FormatStyle(3)  =   "frmShowAnalisisGastosxCenCosto.frx":0826
      FormatStyle(4)  =   "frmShowAnalisisGastosxCenCosto.frx":08DA
      FormatStyle(5)  =   "frmShowAnalisisGastosxCenCosto.frx":09B2
      FormatStyle(6)  =   "frmShowAnalisisGastosxCenCosto.frx":0A6A
      FormatStyle(7)  =   "frmShowAnalisisGastosxCenCosto.frx":0B4A
      FormatStyle(8)  =   "frmShowAnalisisGastosxCenCosto.frx":1002
      ImageCount      =   1
      ImagePicture(1) =   "frmShowAnalisisGastosxCenCosto.frx":144E
      PrinterProperties=   "frmShowAnalisisGastosxCenCosto.frx":17A0
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   2655
      TabIndex        =   12
      Top             =   8520
      Width           =   5205
      _ExtentX        =   9181
      _ExtentY        =   1191
      Custom          =   $"frmShowAnalisisGastosxCenCosto.frx":1978
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   765
      Top             =   8625
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmShowAnalisisGastosxCenCosto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim strSQL As String

Private Sub Form_Load()
    txtAno = sAnoContableVigente
    txtPeriodo.Text = "01"
    txtPeriodo_Final.Text = "12"

    txtCod_Moneda.Text = "SOL"
    txtDigitos.Text = DevuelveCampo("SELECT MAX(LEN(COD_CTACONT)) FROM dbo.CN_PlanContable  WHERE ANO = '" & txtAno.Text & "'", cCONNECT)
End Sub

Private Sub funcBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    
  If txtDigitos.Text = "" Then
    MsgBox "Ingrese El Nivel De Digitos", vbInformation, "Mensaje"
    Exit Sub
  Else
    Buscar
  End If
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            If GridEX1.RowCount = 0 Then Exit Sub
            
              If txtDigitos.Text = "" Then
                  MsgBox "Ingrese El Nivel De Digitos", vbInformation, "Mensaje"
                  Exit Sub
                Else
                  Call Reporte
                End If
        Case "SALDOSXSUBDIARIO"
        Case "VERMOVIM"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmShowConsultaMovim
            frmShowConsultaMovim.txtAno = txtAno
            frmShowConsultaMovim.txtPeriodo = txtPeriodo
            frmShowConsultaMovim.txtCuenta = GridEX1.Value(GridEX1.Columns("Cod_CtaCont").Index)
            frmShowConsultaMovim.txtDes_Cuenta = GridEX1.Value(GridEX1.Columns("DES_CtaCont").Index)
            frmShowConsultaMovim.fraDatos.Visible = False
            frmShowConsultaMovim.WindowState = 0
            frmShowConsultaMovim.sOpcion = "6"
            frmShowConsultaMovim.sCod_CenCosto = GridEX1.Value(GridEX1.Columns("COD_CENCOSTO").Index)
            frmShowConsultaMovim.Buscar
            frmShowConsultaMovim.fraMovim.Top = frmShowConsultaMovim.fraDatos.Top
            frmShowConsultaMovim.FunctButt1.Top = frmShowConsultaMovim.fraDatos.Top
            frmShowConsultaMovim.FunctButt1.ChangeProperty "ENABLED", 0, False
            frmShowConsultaMovim.FunctButt1.ChangeProperty "ENABLED", 1, False
            frmShowConsultaMovim.FunctButt1.ChangeProperty "ENABLED", 2, False
            frmShowConsultaMovim.Show vbModal
            Set frmShowConsultaMovim = Nothing
            
        Case "VERDETALLE"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmVerSigNivelAcumuladoGastosxCostos
            frmVerSigNivelAcumuladoGastosxCostos.txtAno = txtAno
            frmVerSigNivelAcumuladoGastosxCostos.txtPeriodo = txtPeriodo
            frmVerSigNivelAcumuladoGastosxCostos.txtPeriodo_Final = txtPeriodo_Final
            frmVerSigNivelAcumuladoGastosxCostos.txtCod_Moneda = txtCod_Moneda
            frmVerSigNivelAcumuladoGastosxCostos.txtCod_CenCosto = GridEX1.Value(GridEX1.Columns("COD_CENCOSTO").Index)
            frmVerSigNivelAcumuladoGastosxCostos.txtCod_Cuenta = GridEX1.Value(GridEX1.Columns("COD_CTACONT").Index)
            
            frmVerSigNivelAcumuladoGastosxCostos.Buscar
            frmVerSigNivelAcumuladoGastosxCostos.Show vbModal
            Set frmVerSigNivelAcumuladoGastosxCostos = Nothing
        Case "PROVENMEN"
              If txtDigitos.Text = "" Then
                  MsgBox "Ingrese El Nivel De Digitos", vbInformation, "Mensaje"
                  Exit Sub
                Else
                  Call Reporte_ProMes
                End If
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
txtDigitos.Text = DevuelveCampo("SELECT MAX(LEN(COD_CTACONT)) FROM dbo.CN_PlanContable  WHERE ANO = '" & txtAno & "'", cCONNECT)
End If
End Sub

Private Sub txtCod_CenCosto_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If RTrim(txtCod_CenCosto.Text) = "" Then
            BUSCA_CENTRO_COSTOS 3
        Else
            BUSCA_CENTRO_COSTOS 1
        End If
    Else
        If KeyAscii = vbKeyReturn Then
            funcBuscar.SetFocus
        End If
    End If
End Sub

Private Sub txtDes_Cuenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        BUSCA_CUENTACONTABLE 2
    End If
End Sub



Private Sub txtDigitos_GotFocus()
SelectionText txtDigitos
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
                txtCod_CenCosto.SetFocus
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA  WHERE NOM_MONEDA LIKE '" & Trim(txtNom_Moneda.Text) & "%'"
                Else
                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA "
                End If
                
                oTipo.CARGAR_DATOS
                oTipo.Show 1
                If Codigo <> "" Then
                    txtCod_Moneda.Text = Trim(Codigo)
                    txtNom_Moneda.Text = Trim(Descripcion)
                    txtCod_CenCosto.SetFocus
                End If
                Codigo = "": Descripcion = ""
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
        .CARGAR_DATOS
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

Public Sub Buscar()
On Error GoTo dprDepurar

Dim sSQL As String

sSQL = "CN_Consulta_AnalisisGastosxCentroCostos '$','$','$','$','$','$','$'"
sSQL = VBsprintf(sSQL, txtAno.Text, txtPeriodo.Text, txtPeriodo_Final.Text, txtCod_Moneda.Text, txtCod_CenCosto.Text, txtCuenta.Text, "1")
'sSQL = VBsprintf(sSQL, txtAno.Text, txtPeriodo.Text, txtPeriodo_Final.Text, txtCod_Moneda.Text, txtCod_CenCosto.Text, txtCuenta.Text, "1", txtDigitos.Text)
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

strSQL = sSQL

SeteaGrid1
GridEX1.ContinuousScroll = True

Exit Sub

dprDepurar:
errores err.Number
  
End Sub

Private Sub SeteaGrid1()

GridEX1.Columns("Cod_CtaCont").Width = 1100
GridEX1.Columns("Des_CtaCont").Width = 2805
GridEX1.Columns("Cod_CenCosto").Width = 1200
GridEX1.Columns("Des_Cencosto").Width = 1900
GridEX1.Columns("Imp_Debe01").Visible = False
GridEX1.Columns("Imp_Haber01").Visible = False
GridEX1.Columns("Enero").Width = 1230
GridEX1.Columns("Imp_Debe02").Visible = False
GridEX1.Columns("Imp_Haber02").Visible = False
GridEX1.Columns("Febrero").Width = 1005
GridEX1.Columns("Imp_Debe03").Visible = False
GridEX1.Columns("Imp_Haber03").Visible = False
GridEX1.Columns("Marzo").Width = 1215
GridEX1.Columns("Imp_Debe04").Visible = False
GridEX1.Columns("Imp_Haber04").Visible = False
GridEX1.Columns("Abril").Width = 1245
GridEX1.Columns("Imp_Debe05").Visible = False
GridEX1.Columns("Imp_Haber05").Visible = False
GridEX1.Columns("Mayo").Width = 1200
GridEX1.Columns("Imp_Debe06").Visible = False
GridEX1.Columns("Imp_Haber06").Visible = False
GridEX1.Columns("Junio").Width = 1125
GridEX1.Columns("Imp_Debe07").Visible = False
GridEX1.Columns("Imp_Haber07").Visible = False
GridEX1.Columns("Julio").Width = 1245
GridEX1.Columns("Imp_Debe08").Visible = False
GridEX1.Columns("Imp_Haber08").Visible = False
GridEX1.Columns("Agosto").Width = 1170
GridEX1.Columns("Imp_Debe09").Visible = False
GridEX1.Columns("Imp_Haber09").Visible = False
GridEX1.Columns("Setiembre").Width = 1275
GridEX1.Columns("Imp_Debe10").Visible = False
GridEX1.Columns("Imp_Haber10").Visible = False
GridEX1.Columns("Octubre").Width = 1200
GridEX1.Columns("Imp_Debe11").Visible = False
GridEX1.Columns("Imp_Haber11").Visible = False
GridEX1.Columns("Noviembre").Width = 1140
GridEX1.Columns("Imp_Debe12").Visible = False
GridEX1.Columns("Imp_Haber12").Visible = False
GridEX1.Columns("Diciembre").Width = 1140
GridEX1.Columns("TOTAL").Width = 0
GridEX1.Columns("Cod_CtaCont").Caption = "Cod_CtaCont"
GridEX1.Columns("Des_CtaCont").Caption = "Des_CtaCont"
GridEX1.Columns("Cod_CenCosto").Caption = "Cod_CenCosto"
GridEX1.Columns("Des_Cencosto").Caption = "Des_Cencosto"
GridEX1.Columns("Imp_Debe01").Caption = "Imp_Debe01"
GridEX1.Columns("Imp_Haber01").Caption = "Imp_Haber01"
GridEX1.Columns("Enero").Caption = "Enero"
GridEX1.Columns("Imp_Debe02").Caption = "Imp_Debe02"
GridEX1.Columns("Imp_Haber02").Caption = "Imp_Haber02"
GridEX1.Columns("Febrero").Caption = "Febrero"
GridEX1.Columns("Imp_Debe03").Caption = "Imp_Debe03"
GridEX1.Columns("Imp_Haber03").Caption = "Imp_Haber03"
GridEX1.Columns("Marzo").Caption = "Marzo"
GridEX1.Columns("Imp_Debe04").Caption = "Imp_Debe04"
GridEX1.Columns("Imp_Haber04").Caption = "Imp_Haber04"
GridEX1.Columns("Abril").Caption = "Abril"
GridEX1.Columns("Imp_Debe05").Caption = "Imp_Debe05"
GridEX1.Columns("Imp_Haber05").Caption = "Imp_Haber05"
GridEX1.Columns("Mayo").Caption = "Mayo"
GridEX1.Columns("Imp_Debe06").Caption = "Imp_Debe06"
GridEX1.Columns("Imp_Haber06").Caption = "Imp_Haber06"
GridEX1.Columns("Junio").Caption = "Junio"
GridEX1.Columns("Imp_Debe07").Caption = "Imp_Debe07"
GridEX1.Columns("Imp_Haber07").Caption = "Imp_Haber07"
GridEX1.Columns("Julio").Caption = "Julio"
GridEX1.Columns("Imp_Debe08").Caption = "Imp_Debe08"
GridEX1.Columns("Imp_Haber08").Caption = "Imp_Haber08"
GridEX1.Columns("Agosto").Caption = "Agosto"
GridEX1.Columns("Imp_Debe09").Caption = "Imp_Debe09"
GridEX1.Columns("Imp_Haber09").Caption = "Imp_Haber09"
GridEX1.Columns("Setiembre").Caption = "Setiembre"
GridEX1.Columns("Imp_Debe10").Caption = "Imp_Debe10"
GridEX1.Columns("Imp_Haber10").Caption = "Imp_Haber10"
GridEX1.Columns("Octubre").Caption = "Octubre"
GridEX1.Columns("Imp_Debe11").Caption = "Imp_Debe11"
GridEX1.Columns("Imp_Haber11").Caption = "Imp_Haber11"
GridEX1.Columns("Noviembre").Caption = "Noviembre"
GridEX1.Columns("Imp_Debe12").Caption = "Imp_Debe12"
GridEX1.Columns("Imp_Haber12").Caption = "Imp_Haber12"
GridEX1.Columns("Diciembre").Caption = "Diciembre"
GridEX1.Columns("TOTAL").Caption = "TOTAL"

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





Private Sub BUSCA_CENTRO_COSTOS(Tipo As Integer)
On Error GoTo errx
Dim strSQL  As String

    Select Case Tipo
    Case 1:
        strSQL = "SELECT Cod_CenCost as 'Código', Des_CenCost as 'Descripción' " & _
                 "FROM Tg_CenCosto WHERE Cod_CenCost like '" & Trim(txtCod_CenCosto.Text) & "%' ORDER BY Cod_CenCost"
                
    Case 2, 3:
            strSQL = "SELECT Cod_CenCost AS 'Código', " & _
            " Des_CenCost as 'Descripción' " & _
            "FROM Tg_CenCosto " & _
            "WHERE Des_CenCost LIKE '%" & Trim(Me.txtDes_CenCosto.Text) & "%' ORDER BY 2"
    End Select
    
    With frmBusqGeneral3
        .Caption = "Buscar Cuenta"
        .sQuery = strSQL
        .CARGAR_DATOS
        Set .oParent = Me
        
        .gexLista.Columns("cóDIGO").Caption = "Código"
        .gexLista.Columns("Descripción").Caption = "Desc. Cuenta"
        
        .gexLista.Columns("Descripción").Width = 4800
                
        If .gexLista.RowCount > 1 Then
            .Show vbModal
        Else
            Codigo = .gexLista.Value(.gexLista.Columns("cóDIGO").Index)
            Descripcion = .gexLista.Value(.gexLista.Columns("Descripción").Index)
        End If
            
        
        If .gexLista.RowCount > 0 And Not .bCancel Then
            txtCod_CenCosto = Codigo
            txtDes_CenCosto = Descripcion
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
Dim sSQLL As String

sSQLL = "CN_Consulta_AnalisisGastosxCentroCostos_Listado '$','$','$','$','$','$',$"
sSQLL = VBsprintf(sSQLL, txtAno.Text, txtPeriodo_Final.Text, txtCod_Moneda.Text, txtCod_CenCosto.Text, txtCuenta.Text, "1", txtDigitos.Text)


Ruta = vRuta & "\RptAnalisisGastos.XLT"
Set oo = CreateObject("excel.application")
oo.workbooks.Open Ruta
oo.Visible = False
oo.DisplayAlerts = False
oo.run "Reporte", strSQL, sSQLL, cCONNECT, Trim(txtDes_CenCosto), Trim(txtAno.Text), Trim(txtPeriodo.Text), 1, Trim(txtPeriodo_Final)
oo.Visible = True
Set oo = Nothing

Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Reporte"
End Sub


Private Sub Reporte_ProMes()

Dim oo As Object
Dim Ruta As String, Rs As New ADODB.Recordset
On Error GoTo errReporte


If txtPeriodo = "" Or txtPeriodo = "00" Then
  MsgBox "Ingrese un Periodo", vbInformation, "AVISO"
  Exit Sub
End If

'Set rs = CargarRecordSetDesconectado("CN_Consulta_AnalisisGastosxCentroCostos '" & txtAno & "','" & txtPeriodo & "','','" & txtCod_Moneda & "','" & txtCod_CenCosto & "','','3'," & txtDigitos.Text & "", cCONNECT)
Set Rs = CargarRecordSetDesconectado("CN_Consulta_AnalisisGastosxCentroCostos '" & txtAno & "','" & txtPeriodo & "','','" & txtCod_Moneda & "','" & txtCod_CenCosto & "','','3'", cCONNECT)

If Rs.BOF And Rs.EOF Then
  MsgBox "No hay Registro q Imprimir", vbInformation, "AVISO"
  Exit Sub
End If

Ruta = vRuta & "\rpContaCentroCostos.XLT"
Set oo = CreateObject("excel.application")
oo.workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False
oo.run "Reporte", Rs, "COSTO DE PRODUCCION Y VENTAS DE MES DE " & Format(CDate(txtAno & "/" & txtPeriodo & "/01"), "MMMM") & " DE " & txtAno, txtAno.Text, txtPeriodo.Text, cCONNECT
Set oo = Nothing

Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Reporte"
End Sub

