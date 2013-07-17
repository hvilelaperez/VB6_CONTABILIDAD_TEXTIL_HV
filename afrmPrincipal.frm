VERSION 5.00
Begin VB.Form afrmPrincipal1 
   Caption         =   "Form1"
   ClientHeight    =   9225
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9225
   LinkTopic       =   "Form1"
   ScaleHeight     =   9225
   ScaleWidth      =   9225
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command47 
      Caption         =   "Generar Voucher Letra"
      Height          =   465
      Left            =   7080
      TabIndex        =   47
      Top             =   1890
      Width           =   1725
   End
   Begin VB.CommandButton Command46 
      Caption         =   "Cancelación Masiva Letras"
      Height          =   465
      Left            =   7080
      TabIndex        =   46
      Top             =   1260
      Width           =   1725
   End
   Begin VB.CommandButton Command45 
      Caption         =   "Registro Libro Registro de Costos"
      Height          =   495
      Left            =   7080
      TabIndex        =   45
      Top             =   720
      Width           =   1740
   End
   Begin VB.CommandButton CmdRegLibInventarioBalance 
      Caption         =   "Registro Libro de Inventario y Balance"
      Height          =   495
      Left            =   7095
      TabIndex        =   44
      Top             =   120
      Width           =   1740
   End
   Begin VB.CommandButton Command44 
      Caption         =   "Command44"
      Height          =   615
      Left            =   5400
      TabIndex        =   43
      Top             =   8400
      Width           =   1455
   End
   Begin VB.CommandButton Command43 
      Caption         =   "Validar Contribuyentes"
      Height          =   495
      Left            =   5280
      TabIndex        =   42
      Top             =   7680
      Width           =   1695
   End
   Begin VB.CommandButton Command42 
      Caption         =   "Actualizar Información Contribuyentes"
      Height          =   495
      Left            =   5280
      TabIndex        =   41
      Top             =   7080
      Width           =   1695
   End
   Begin VB.CommandButton Command41 
      Caption         =   "Autodetraccion"
      Height          =   495
      Left            =   5280
      TabIndex        =   40
      Top             =   6480
      Width           =   1695
   End
   Begin VB.CommandButton Command40 
      Caption         =   "Act Masiva Doc Compra- Detracciones"
      Height          =   495
      Left            =   5280
      TabIndex        =   39
      Top             =   5760
      Width           =   1695
   End
   Begin VB.CommandButton Command39 
      Caption         =   "Analitica por Cuenta"
      Height          =   495
      Left            =   5280
      TabIndex        =   38
      Top             =   5040
      Width           =   1695
   End
   Begin VB.CommandButton Command38 
      Caption         =   "Sueldos Salarios Cta Cont"
      Height          =   495
      Left            =   5280
      TabIndex        =   37
      Top             =   4320
      Width           =   1695
   End
   Begin VB.CommandButton Command37 
      Caption         =   "Cuenta Corriente"
      Height          =   495
      Left            =   5280
      TabIndex        =   36
      Top             =   3720
      Width           =   1695
   End
   Begin VB.CommandButton Command36 
      Caption         =   "Requerimiento Sunat"
      Height          =   495
      Left            =   5280
      TabIndex        =   35
      Top             =   3120
      Width           =   1695
   End
   Begin VB.CommandButton Command35 
      Caption         =   "Provisión de DrawBack"
      Height          =   495
      Left            =   5280
      TabIndex        =   34
      Top             =   2520
      Width           =   1695
   End
   Begin VB.CommandButton Command34 
      Caption         =   "analisis de cuenta destino"
      Height          =   495
      Left            =   5280
      TabIndex        =   33
      Top             =   1920
      Width           =   1695
   End
   Begin VB.CommandButton Command33 
      Caption         =   "comparativo"
      Height          =   375
      Left            =   5280
      TabIndex        =   32
      Top             =   1320
      Width           =   1695
   End
   Begin VB.CommandButton Command32 
      Caption         =   "Reversión Asiento Cierre"
      Height          =   495
      Left            =   5280
      TabIndex        =   31
      Top             =   720
      Width           =   1695
   End
   Begin VB.CommandButton Command31 
      Caption         =   "Consistencia Registro Asientos"
      Height          =   495
      Left            =   5280
      TabIndex        =   30
      Top             =   120
      Width           =   1695
   End
   Begin VB.CommandButton Command30 
      Caption         =   "Plantillas Distribucion Centros Costos"
      Height          =   615
      Left            =   2640
      TabIndex        =   29
      Top             =   8280
      Width           =   2535
   End
   Begin VB.CommandButton Command29 
      Caption         =   "Resumen Diario Auxiliar"
      Height          =   612
      Left            =   0
      TabIndex        =   28
      Top             =   8160
      Width           =   2500
   End
   Begin VB.CommandButton Command28 
      Caption         =   "ANALISIS DE LAS CARGAS POR NATURALEZA"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   612
      Left            =   2640
      TabIndex        =   27
      Top             =   7680
      Width           =   2500
   End
   Begin VB.CommandButton Command27 
      Caption         =   "Consulta de Asientos Contables"
      Height          =   612
      Left            =   0
      TabIndex        =   26
      Top             =   7560
      Width           =   2500
   End
   Begin VB.CommandButton Command26 
      Caption         =   "Consulta Cta Cte Contable (Historica) [ECN]"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   612
      Left            =   0
      TabIndex        =   25
      Top             =   6960
      Width           =   2500
   End
   Begin VB.CommandButton Command25 
      Caption         =   "Resultados Anuales"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   612
      Left            =   2640
      TabIndex        =   24
      Top             =   7020
      Width           =   2500
   End
   Begin VB.CommandButton Command24 
      Caption         =   "Cierre de Subdiarios"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   612
      Left            =   2640
      TabIndex        =   23
      Top             =   6420
      Width           =   2500
   End
   Begin VB.CommandButton Command23 
      Caption         =   "Status de Cierre Mes Informacion Contable"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   612
      Left            =   30
      TabIndex        =   22
      Top             =   6300
      Width           =   2500
   End
   Begin VB.CommandButton Command22 
      Caption         =   "Movimientos de Almacen"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   612
      Left            =   2640
      TabIndex        =   21
      Top             =   5760
      Width           =   2500
   End
   Begin VB.CommandButton Command21 
      Caption         =   "Cierre Anual Contable"
      Height          =   612
      Left            =   50
      TabIndex        =   20
      Top             =   5700
      Width           =   2500
   End
   Begin VB.CommandButton Command20 
      Caption         =   "Analisis de Gastos Indirectos por CC"
      Height          =   495
      Left            =   2650
      TabIndex        =   19
      Top             =   5280
      Width           =   2500
   End
   Begin VB.CommandButton Command19 
      Caption         =   "Generar Documen Diversos"
      Height          =   465
      Left            =   50
      TabIndex        =   18
      Top             =   5250
      Width           =   2500
   End
   Begin VB.CommandButton Command18 
      Caption         =   "Generar Analíticas Docum. Diversos"
      Height          =   495
      Left            =   2650
      TabIndex        =   17
      Top             =   4740
      Width           =   2500
   End
   Begin VB.CommandButton Command17 
      Caption         =   "Ajuste por Diferencia de Cambio"
      Height          =   495
      Left            =   50
      TabIndex        =   16
      Top             =   4740
      Width           =   2500
   End
   Begin VB.CommandButton Command16 
      Caption         =   "Command16"
      Height          =   495
      Left            =   2650
      TabIndex        =   15
      Top             =   4230
      Width           =   2500
   End
   Begin VB.CommandButton Command15 
      Caption         =   "Reporte de Pagos Realizados"
      Height          =   495
      Left            =   50
      TabIndex        =   14
      Top             =   4230
      Width           =   2500
   End
   Begin VB.CommandButton Command14 
      Caption         =   "Distribucion Acumulada de Cargas"
      Height          =   540
      Left            =   2650
      TabIndex        =   13
      Top             =   720
      Width           =   2500
   End
   Begin VB.CommandButton Command13 
      Caption         =   "Balance comprobacion Final"
      Height          =   540
      Left            =   2650
      TabIndex        =   12
      Top             =   120
      Width           =   2500
   End
   Begin VB.CommandButton Command12 
      Caption         =   "Centro de Costos"
      Height          =   540
      Left            =   2650
      TabIndex        =   11
      Top             =   1870
      Width           =   2500
   End
   Begin VB.CommandButton Command11 
      Caption         =   "Cambio de Periodo"
      Height          =   540
      Left            =   2650
      TabIndex        =   10
      Top             =   1290
      Width           =   2500
   End
   Begin VB.CommandButton Command10 
      Caption         =   "Generar Cta Cte Contable"
      Height          =   660
      Left            =   2650
      TabIndex        =   9
      Top             =   3555
      Width           =   2500
   End
   Begin VB.CommandButton Command9 
      Caption         =   "Periodos de Trabajo"
      Height          =   540
      Left            =   2650
      TabIndex        =   8
      Top             =   3000
      Width           =   2500
   End
   Begin VB.CommandButton Command8 
      Caption         =   "Reportes"
      Height          =   540
      Left            =   2650
      TabIndex        =   7
      Top             =   2445
      Width           =   2500
   End
   Begin VB.CommandButton Command7 
      Caption         =   "Análisis Gastos por Centro de Costos"
      Height          =   660
      Left            =   50
      TabIndex        =   6
      Top             =   3550
      Width           =   2500
   End
   Begin VB.CommandButton Command6 
      Caption         =   "Reportes Contabilidad"
      Height          =   540
      Left            =   50
      TabIndex        =   5
      Top             =   3000
      Width           =   2500
   End
   Begin VB.CommandButton Command5 
      Caption         =   "Plan de Cuentas"
      Height          =   540
      Left            =   50
      TabIndex        =   4
      Top             =   120
      Width           =   2500
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Saldos CtaCte Historica"
      Height          =   540
      Left            =   50
      TabIndex        =   3
      Top             =   2450
      Width           =   2500
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Saldos x Tipo de Diario"
      Height          =   540
      Left            =   50
      TabIndex        =   2
      Top             =   1875
      Width           =   2500
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Saldos"
      Height          =   540
      Left            =   50
      TabIndex        =   1
      Top             =   1300
      Width           =   2500
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Asientos"
      Height          =   540
      Left            =   50
      TabIndex        =   0
      Top             =   700
      Width           =   2500
   End
End
Attribute VB_Name = "afrmPrincipal1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdRegLibInventarioBalance_Click()
FrmRegLibroInvBalance.Show 1
End Sub

Private Sub Command1_Click()
     
     
    Main2 frmShowCN_Movimientos
     
    'Load frmShowCN_Movimientos
    'frmShowCN_Movimientos.Show vbModal
    'Set frmShowCN_Movimientos = Nothing
End Sub


Private Sub Command10_Click()
    Load frmGenerarCtaCteHistorica
    frmGenerarCtaCteHistorica.Show vbModal
    Set frmGenerarCtaCteHistorica = Nothing
End Sub

Private Sub Command11_Click()
    Load frmCambioPeriodo
    frmCambioPeriodo.Show vbModal
    Set frmCambioPeriodo = Nothing
End Sub

Private Sub Command12_Click()
    Load frmShowCentroCostos
    frmShowCentroCostos.Show vbModal
    Set frmShowCentroCostos = Nothing
End Sub

Private Sub Command13_Click()
  frmShowBalanceComprobacion.Show 1
End Sub

Private Sub Command14_Click()
    Load frmShowDistribucionGastosxCenCosto
    frmShowDistribucionGastosxCenCosto.Show vbModal
    Set frmShowDistribucionGastosxCenCosto = Nothing
End Sub

Private Sub Command15_Click()
    frmReportedeDocumentos.Show 1
End Sub

Private Sub Command16_Click()
FrmAddDocum.Show 1
End Sub

Private Sub Command17_Click()
    Load frmDifCambio
    frmDifCambio.Show vbModal
    Set frmDifCambio = Nothing
End Sub

Private Sub Command18_Click()
    Load frmGenAnaliDocumDiv
    frmGenAnaliDocumDiv.Show vbModal
    Set frmGenAnaliDocumDiv = Nothing
End Sub

Private Sub Command19_Click()
    Load frmGenerarDocumDiversos
    frmGenerarDocumDiversos.Show vbModal
    Set frmGenerarDocumDiversos = Nothing
End Sub

Private Sub Command2_Click()
    Main2 frmShowSaldos
    'Load frmShowSaldos
    'frmShowSaldos.Show vbModal
    'Set frmShowSaldos = Nothing
End Sub

Private Sub Command20_Click()

    Load frmGastosIndirectos
    frmGastosIndirectos.Show vbModal
    Set frmGastosIndirectos = Nothing
End Sub
Private Sub Command21_Click()
    frmCierreAnualContable.Show 1
End Sub

Private Sub Command22_Click()
    'Load frmGenerarCtaCteHistorica_ajuste
    'frmGenerarCtaCteHistorica_ajuste.Show 1
    'Set frmGenerarCtaCteHistorica_ajuste = Nothing
    frmShowCN_Movimientos.Show 1
End Sub

Private Sub Command23_Click()
    Load frmStatusCierreMesInfoConta
    frmStatusCierreMesInfoConta.Show vbModal
    Set frmStatusCierreMesInfoConta = Nothing
End Sub

Private Sub Command24_Click()
    Load frmShowCierreTipoDiario
    frmShowCierreTipoDiario.Show vbModal
    Set frmShowCierreTipoDiario = Nothing
End Sub

Private Sub Command25_Click()
    Load frmResultadosAnuales
    frmResultadosAnuales.Show vbModal
    Set frmResultadosAnuales = Nothing
    
End Sub

Private Sub Command26_Click()
    frmShowSaldosDocum.Show 1
End Sub

Private Sub Command27_Click()
    Load frmConsultaContable
    frmConsultaContable.Show vbModal
    Set frmConsultaContable = Nothing
End Sub

Private Sub Command28_Click()
Load frmShowCargasXNaturaleza
frmShowCargasXNaturaleza.Show vbModal
Set frmShowCargasXNaturaleza = Nothing

End Sub

Private Sub Command29_Click()
Load frmResumenDiarioAuxiliar
frmResumenDiarioAuxiliar.Show vbModal
Set frmResumenDiarioAuxiliar = Nothing
End Sub

Private Sub Command3_Click()
    Load frmShowSaldosxTDiario
    frmShowSaldosxTDiario.Show vbModal
    Set frmShowSaldosxTDiario = Nothing
End Sub

Private Sub Command30_Click()
Load Frm_Plantillas_Distribucion
Frm_Plantillas_Distribucion.Show vbModal
End Sub

Private Sub Command31_Click()
    FrmRptConsistenciaAsientos.Show 1
End Sub

Private Sub Command32_Click()
    Frm_ReverAsiCie.Show 1
End Sub



Private Sub Command33_Click()
FrmComparativoCuenta.Show 1
End Sub

Private Sub Command34_Click()
FrmAnalisisDetalle.Show 1
End Sub

Private Sub Command35_Click()
    FrmProvision_DrawBack.Show 1
End Sub

Private Sub Command36_Click()
FrmReq_sunat.Show 1
End Sub

Private Sub Command37_Click()
    FrmCuentaCorriente.Show 1
End Sub

Private Sub Command38_Click()
frmAnaSueldosSalarioCtaCont.Show 1
End Sub

Private Sub Command39_Click()
    FrmAnalitica_Cuenta.Show 1
End Sub

Private Sub Command4_Click()
    Load frmShowSaldosDocum
    frmShowSaldosDocum.Show vbModal
    Set frmShowSaldosDocum = Nothing
End Sub

Private Sub Command40_Click()
    frmShowActualizacionDocumCompra.Show 1
End Sub

Private Sub Command41_Click()
    frmShowAutoDetraccion.Show 1
End Sub

Private Sub Command42_Click()
    frmActualizaDAtosContribuyentes.Show 1
End Sub

Private Sub Command43_Click()
    frmShowValidaNoHabidoHalladoAnexoContable.Show 1
End Sub

Private Sub Command44_Click()
FrmReq_sunat_New.Show
End Sub

Private Sub Command45_Click()
frmShowRegistroCostos.Show vbModal
End Sub

Private Sub Command46_Click()
FrmCancelaciónMasiva.Show vbModal
End Sub

Private Sub Command47_Click()
    frmLetra.Show vbModal
End Sub

Private Sub Command5_Click()
    Main2 FrmPlanContable
    'Load FrmPlanContable
    'FrmPlanContable.Show vbModal
    'Set FrmPlanContable = Nothing
End Sub

Private Sub Command6_Click()
Load FrmReportesContables
FrmReportesContables.Show vbModal
End Sub

Private Sub Command7_Click()
    Load frmShowAnalisisGastosxCenCosto
    frmShowAnalisisGastosxCenCosto.Show vbModal
    Set frmShowAnalisisGastosxCenCosto = Nothing
End Sub

Private Sub Command8_Click()
    Load frmAcumuladordeSaldos
    frmAcumuladordeSaldos.Show vbModal
    Set frmAcumuladordeSaldos = Nothing
End Sub

Private Sub Command9_Click()
    Load frmCierrePeriodos
    frmCierrePeriodos.Show vbModal
    Set frmCierrePeriodos = Nothing
    
End Sub

Private Sub Form_Load()
'cCONNECT = "Provider=sqloledb;Server=hialpesa4;Database=inkadesigns;Integrated Security=SSPI;"
'cCONNECT = "Provider=sqloledb;Server=HIALPESA4;Database=INKADESIGNS;Integrated Security=SSPI;"
'cCONNECT = "Provider=sqloledb;Server=CESARATOCHE;Database=DESARROLLO;Integrated Security=SSPI;"
'cCONNECT = "Provider=sqloledb;Server=SERVER_DEV;Database=HIALPESA;Integrated Security=SSPI;"

'cCONNECT = "Provider=sqloledb;Server=CATOCHE\SQL2008r2;Database=PS20131220;Integrated Security=SSPI;"
'cSEGURIDAD = "Provider=sqloledb;Server=hialpesa4;Database=SEGURIDAD;Integrated Security=SSPI;"

cCONNECT = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=PRECOTEX_TEXTIL;Data Source=SERVERDATA"
'cCONNECT = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=PRECOTEX_TEXTIL310522;Data Source=192.168.1.37"
cSEGURIDAD = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=SEGURIDAD;Data Source=SERVERDATA"


'cCONNECT = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=CYAN_PERU;Data Source=SERVERDATA"
'cCONNECT = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=VYD;Data Source=SERVERDATA"
'* cCONNECT = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=PRECOTEX_TEXTIL;Data Source=SVRSQLBACKUP"
'* cSEGURIDAD = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=SEGURIDAD;Data Source=SERVERDATA"

'''cSEGURIDAD = "Provider=sqloledb;Server=CESARATOCHE2\SQL2005;Database=SEGURIDAD;Integrated Security=SSPI;"

vusu = "LUZ"
'vusu = "GGONZALES"
vper = "0900"
vemp = "57"
vRuta = App.Path
iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))

sAnoPeriodoContableVigente = "201509"
sAnoContableVigente = Mid(sAnoPeriodoContableVigente, 1, 4)
sPeriodoContableVigente = Mid(sAnoPeriodoContableVigente, 5, 2)


End Sub
