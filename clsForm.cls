VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 1  'vbDataSource
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'''

Private mConnect As String
Private Declare Function PutFocus Lib "user32" _
   Alias "SetFocus" _
  (ByVal hwnd As Long) As Long

Private Const EM_LINESCROLL = &HB6



Public Property Get NOMBRE_DLL() As String
    NOMBRE_DLL = "Contabilidad5_V2"
End Property



Public Property Get Language() As Integer
    Language = iLanguage
End Property
Public Property Let Language(ByVal vNewValue As Integer)
    iLanguage = vNewValue
End Property

Public Property Get Parent() As Object
    Set Parent = oMDIParent
End Property

Public Property Let Parent(ByRef vNewValue As Object)
    Set oMDIParent = vNewValue
    If IsNumeric(oMDIParent.Tag) Then
        AnoPeriodoContableVigente = oMDIParent.Tag
    End If
End Property




Public Property Let Rutas(ByVal mRutas As Variant)
    vRuta = mRutas
End Property
Public Property Get Rutas()
    Rutas = vRuta
End Property
Public Property Let Cod_Empresa(ByVal mCod_Empresa As String)
    vemp = mCod_Empresa
    vemp1 = vemp
    bCargaConexion = True
End Property
Public Property Let Cod_Perfil(ByVal mCod_Perfil As String)
    vper = mCod_Perfil
End Property
Public Property Let Cod_Opcion(ByVal mCod_Opcion As String)
    gsCod_Opcion = mCod_Opcion
End Property
Public Property Let Key_Node(ByVal mKey_Node As String)
    'gsKey_Node = mKey_Node
End Property
Public Property Let Permisos(ByVal mPermisos As String)
    'gsPermisos = mPermisos
End Property
Public Property Let Nom_Empresa(ByVal vNewValue As String)
    'gsNomEmpresa = vnewvalue
End Property

Public Property Let Nom_Aplicacion(ByVal vNewValue As String)
    'gsNomAplicacion = vnewvalue
End Property

Public Property Let Nom_Opcion(ByVal vNewValue As String)
    vNomFor = vNewValue
End Property

Public Property Let UserName(ByVal vNewValue As String)
    vusu = vNewValue
End Property

Public Property Get UserName() As String
    UserName = vusu
End Property

Public Property Let ConnectEmpresa(ByVal vNewValue As String)
    mConnect = vNewValue
    cCONNECT = mConnect
End Property

Public Property Let ConnectSeguridad(ByVal vNewValue As String)
    cSEGURIDAD = vNewValue
End Property

Public Function GetForm(sFormName) As Object
    sFormName = Trim(UCase(sFormName))
    
    Select Case sFormName
    Case "FRMSHOWACTUALIZACIONDOCUMCOMPRA"
        Set GetForm = New frmShowActualizacionDocumCompra
    Case "FRMSHOWCN_MOVIMIENTOS"
        Set GetForm = New frmShowCN_Movimientos
    Case "FRMCAMBIOPERIODO"
        Set GetForm = New frmCambioPeriodo
    Case "FRMSHOWSALDOS"
        Set GetForm = New frmShowSaldos
    Case "FRMSHOWSALDOSXTDIARIO"
        Set GetForm = New frmShowSaldosxTDiario
    Case "FRMSHOWSALDOSDOCUM"
        Set GetForm = New frmShowSaldosDocum
    Case "FRMPLANCONTABLE"
        Set GetForm = New FrmPlanContable
    Case "FRMREPORTESCONTABLES"
        Set GetForm = New FrmReportesContables
    Case "FRMSHOWANALISISGASTOSXCENCOST"
        Set GetForm = New frmShowAnalisisGastosxCenCost
    Case "FRMSHOWANALISISGASTOSXCENCOSTO"
        Set GetForm = New frmShowAnalisisGastosxCenCosto
    Case "FRMACUMULADORDESALDOS"
        Set GetForm = New frmAcumuladordeSaldos
    Case "FRMCIERREPERIODOS"
        Set GetForm = New frmCierrePeriodos
    Case "FRMGENERARCTACTEHISTORICA"
        Set GetForm = New frmGenerarCtaCteHistorica
    Case "FRMREPORTESCONTABLES"
        Set GetForm = New FrmReportesContables
    Case "FRMSHOWCENTROCOSTOS"
        Set GetForm = New frmShowCentroCostos
    Case "FRMRPTCONSISTENCIAASIENTOS"
        Set GetForm = New FrmRptConsistenciaAsientos
    Case "FRMSHOWDISTRIBUCIONGASTOSXCENCOSTO"
        Set GetForm = New frmShowDistribucionGastosxCenCosto
    Case "FRMREPORTEDEDOCUMENTOS"
        Set GetForm = New frmReportedeDocumentos
    Case "FRMDIFCAMBIO"
        Set GetForm = New frmDifCambio
    Case "AFRMPRINCIPAL1"
        Set GetForm = New afrmPrincipal1
    Case "FRMGENANALIDOCUMDIV"
        Set GetForm = New frmGenAnaliDocumDiv
    Case "FRMGENERARDOCUMDIVERSOS"
        Set GetForm = New frmGenerarDocumDiversos
    Case "FRMGASTOSINDIRECTOS"
        Set GetForm = New frmGastosIndirectos
    Case "FRMCIERREANUALCONTABLE"
        Set GetForm = New frmCierreAnualContable
    Case "FRMSTATUSCIERREMESINFOCONTA"
        Set GetForm = New frmStatusCierreMesInfoConta
    Case "FRMSHOWCIERRETIPODIARIO"
        Set GetForm = New frmShowCierreTipoDiario
    Case "FRMRESULTADOSANUALES"
        Set GetForm = New frmResultadosAnuales
    Case "FRMTRANSFERENCIASALDOSCONTABLES"
        Set GetForm = New frmTransferenciaSaldosContables
    Case "FRMCONSULTACONTABLE"
        Set GetForm = New frmConsultaContable
    Case "FRMSHOWCARGASXNATURALEZA"
        Set GetForm = New frmShowCargasXNaturaleza
    Case "FRMRESUMENDIARIOAUXILIAR"
        Set GetForm = New frmResumenDiarioAuxiliar
    Case "FRM_PLANTILLAS_DISTRIBUCION"
        Set GetForm = New Frm_Plantillas_Distribucion
        
    Case "FRMSHOWSALDOSCUENTAXTIPODIARIO"
        Set GetForm = New frmShowSaldosCuentaxTipoDiario
    Case "FRMSHOWLINEASCUENTACONTABLE"
        Set GetForm = New frmShowLineasCuentaContable

    Case "FRMCOMPARATIVOCUENTA"
        Set GetForm = New FrmComparativoCuenta
    
    Case "FRMANALISISDETALLE"
        Set GetForm = New FrmAnalisisDetalle
    Case "FRMPROVISION_DRAWBACK"
        Set GetForm = New FrmProvision_DrawBack
        
    Case "FRMCUENTACORRIENTE"
        Set GetForm = New FrmCuentaCorriente
        
    Case "FRMREQ_SUNAT"
        Set GetForm = New FrmReq_sunat
        
    Case "FRMANALITICA_CUENTA"
        Set GetForm = New FrmAnalitica_Cuenta
        
    Case "FRMSHOWAUTODETRACCION"
        Set GetForm = New frmShowAutoDetraccion
        
    Case "FRMACTUALIZADATOSCONTRIBUYENTES"
        Set GetForm = New frmActualizaDAtosContribuyentes
        
    Case "FRMSHOWVALIDANOHABIDOHALLADOANEXOCONTABLE"
        Set GetForm = New frmShowValidaNoHabidoHalladoAnexoContable
        
    Case "FRMREGLIBROINVBALANCE"
        Set GetForm = New FrmRegLibroInvBalance
        
    Case "FRMSHOWREGISTROCOSTOS"
        Set GetForm = New frmShowRegistroCostos
        
    Case "FRMSHOWCTACTE"
        Set GetForm = New frmShowCtaCte
        
    Case "FRMCANCELACIÓNMASIVA"
        Set GetForm = New FrmCancelaciónMasiva
         
    Case "FRMLETRA"
        Set GetForm = New frmLetra
        
'    Case "FRMREQ_SUNAT_NEW"
'        'Libro Electrónico 2012
'        Set GetForm = New FrmReq_sunat_New
  
  End Select
End Function


Public Function OpenForm(ByVal strFormName As String, ByVal lngParentHwnd As Long) As Long

    Dim objForm As Form
    
    On Error GoTo eH

    'We don't want to allow creating multiple instances of the same form
    'so we return the existing form handle if it is in the Forms collection

    'Set objForm = GetFormVB6(strFormName)
    Set objForm = GetForm(strFormName)

    If objForm Is Nothing Then
                
        'Creates a new instance of the form
        Set objForm = VB.Forms.Add(strFormName)
        OpenForm = objForm.hwnd
    
    
    Else
    
        'If it is already open then return the handle
        OpenForm = objForm.hwnd
    
    End If
    
    Exit Function
    
eH:

    err.Clear
    OpenForm = 0 'Return Error
    
End Function

Public Function GetWindowBorderStyle(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowBorderStyle = -1
    Else
        GetWindowBorderStyle = objForm.BorderStyle
    End If

End Function

Public Sub SetWindowBorderStyle(ByVal lngHandle As Long, ByVal lngBorderStyle As Long)

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If Not objForm Is Nothing Then
        ChangeFormBorder objForm, lngBorderStyle
    End If
 
End Sub

Public Function GetWindowTitle(ByVal lngHandle As Long) As String

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowTitle = ""
    Else
        GetWindowTitle = objForm.Caption
    End If

End Function

Public Function GetWindowWidth(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowWidth = 0
    Else
        GetWindowWidth = objForm.ScaleX(objForm.ScaleWidth, vbTwips, vbPixels)
    End If

End Function

Public Function GetWindowHeight(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowHeight = 0
    Else
        GetWindowHeight = objForm.ScaleX(objForm.ScaleHeight, vbTwips, vbPixels)
    End If

End Function

Public Function GetWindowState(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowState = 0
    Else
        GetWindowState = objForm.WindowState
    End If
    
End Function

Public Function GetStartUpPosition(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetStartUpPosition = 0
    Else
        GetStartUpPosition = objForm.StartUpPosition
    End If

End Function

Public Function ResizeForm(ByVal lngHandle As Long, ByVal lngAncho As Long, ByVal lngAlto As Long)

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then Exit Function

    On Error Resume Next
    
    objForm.Move 0, 0, objForm.ScaleX(lngAncho, vbPixels, vbTwips), objForm.ScaleY(lngAlto, vbPixels, vbTwips)

End Function

Public Function IsFormOpen(ByVal lngHandle As Long) As Boolean

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)
    
    If objForm Is Nothing Then
        IsFormOpen = False
    Else
        IsFormOpen = True
    End If

End Function

Public Function OpenFormCount() As Long

    OpenFormCount = VB.Forms.Count

End Function

Public Sub CloseForm(ByVal lngHandle As Long)
    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)
    
    If objForm Is Nothing Then Exit Sub
    
    Dim oform As Form
    Set oform = GetFormVB6("Frm_Toolbar")
    
    If Not oform Is Nothing Then
        Unload oform
    End If
    
    Unload objForm
    
End Sub

Public Function GetMessage(ByVal lngHandle As Long, ByRef strParameters As String) As String

    strParameters = gstrParameters
    GetMessage = gstrMessage

End Function

Public Sub DeleteMessage()

    gstrMessage = ""
    gstrParameters = ""

End Sub


'------------------------------------------------------------------------------
' Métodos privados
'------------------------------------------------------------------------------

Private Function GetFormVB6(ByVal strFormName As String) As Form

    Dim objForm As Form

    For Each objForm In VB.Forms
        If objForm.Name = strFormName Then
            Set GetFormVB6 = objForm
            Exit Function
        End If
    Next
    
    Set GetFormVB6 = Nothing

End Function

Private Function GetFormByHandle(ByVal lngHandle As Long) As Form

    Dim objForm As Form

    For Each objForm In VB.Forms
        If objForm.hwnd = lngHandle Then
            Set GetFormByHandle = objForm
            Exit Function
        End If
    Next
    
    Set GetFormByHandle = Nothing

End Function

Public Function ShowForm(ByVal sform As String)
    Main2 GetForm(sform)
End Function


Public Sub PrintPreview(ByVal strFormName As String)
    Dim frm As Form
    Dim oGrx As GridEx
    Dim oControl As Control
    
    Set frm = GetFormVB6(strFormName)
    
    For Each oControl In frm.Controls
        If TypeOf oControl Is GridEX20.GridEx Then
            With oControl.PrinterProperties
                .RepeatHeaders = True
                .TranslateColors = True
                '.FooterString(jgexHFLeft) = Now
                'Right footer is set in the BeforePrintPage to indicate page number
            End With
            Load frmPreview
            frmPreview.Move frm.Left, frm.Top, frm.Width, frm.Height
            oControl.PrintPreview frmPreview.grPrev, False
            frmPreview.Show 1
            Set frmPreview = Nothing
            Exit For
        End If
    Next
    
End Sub


Public Sub GetControlFocus(ByVal lngHandle As Long)
On Error GoTo errx
    Dim Success As Long
    Dim SavedWnd As Long
    Dim moveLines As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

         
    'save the window handle of the control that currently has focus
    'If Not objForm.ActiveControl Is Nothing Then
       SavedWnd = objForm.ActiveControl.hwnd
    'End If
       
    'Restore the focus to the original control
    Call PutFocus(lngHandle)
    'If Not objForm.ActiveControl Is Nothing Then
        Call PutFocus(SavedWnd)
    'End If
errx:
    'err.Raise 12555, "Configuración", "Configurando Ventana"
    MsgBox "Configurando Ventana", vbInformation, "Configuración"
    'MsgBox ""
End Sub


Public Property Get AnoPeriodoContableVigente() As String
    AnoPeriodoContableVigente = sAnoPeriodoContableVigente
End Property

Public Property Let AnoPeriodoContableVigente(ByVal vNewValue As String)
    sAnoPeriodoContableVigente = vNewValue
    sAnoContableVigente = Mid(sAnoPeriodoContableVigente, 1, 4)
    sPeriodoContableVigente = Mid(sAnoPeriodoContableVigente, 5, 2)
End Property

