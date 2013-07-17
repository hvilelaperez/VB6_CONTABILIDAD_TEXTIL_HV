VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmActPorDepreciacion 
   Caption         =   "Actualizar Porcentaje de Depreciacion"
   ClientHeight    =   2370
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10065
   LinkTopic       =   "Form1"
   ScaleHeight     =   2370
   ScaleWidth      =   10065
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1695
      Left            =   120
      TabIndex        =   1
      Top             =   0
      Width           =   9855
      Begin VB.TextBox txtCuentaDesHaber 
         Height          =   285
         Left            =   3690
         TabIndex        =   8
         Top             =   1200
         Width           =   5430
      End
      Begin VB.TextBox txtCuentaHaber 
         Height          =   285
         Left            =   2280
         TabIndex        =   7
         Top             =   1200
         Width           =   1290
      End
      Begin VB.TextBox txtCuentaDesDebe 
         Height          =   285
         Left            =   3690
         TabIndex        =   5
         Top             =   720
         Width           =   5430
      End
      Begin VB.TextBox txtCuentaDebe 
         Height          =   285
         Left            =   2280
         TabIndex        =   4
         Top             =   720
         Width           =   1290
      End
      Begin VB.TextBox txtPorcentaje 
         Alignment       =   1  'Right Justify
         Height          =   288
         Left            =   2280
         TabIndex        =   0
         Text            =   "0.000"
         Top             =   240
         Width           =   972
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Cta. Depreciación Haber :"
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   1245
         Width           =   1845
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Cta. Depreciación Debe :"
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   765
         Width           =   1800
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Porc.Depreciacion : "
         Height          =   195
         Left            =   240
         TabIndex        =   2
         Top             =   300
         Width           =   1455
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   3802
      TabIndex        =   3
      Top             =   1800
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmActPorDepreciacion.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmActPorDepreciacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sAno As String
Public sCodCtaCont As String
Public strSQL As String
Public codigo As String
Public descripcion As String
Public TipoAdd As String

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo dprDepurar

Select Case ActionName

Case Is = "GRABAR"
     grabar
Case Is = "CANCELAR"
  Unload Me
End Select

Exit Sub

dprDepurar:

errores err.Number

End Sub

Sub grabar()
 
strSQL = "CN_ACTUALIZA_PORCENTAJE_DEPRECION_ACTIVOFIJO '" & sAno & "','" & sCodCtaCont & "','" & Trim(Me.txtPorcentaje) & "','" & Trim(txtCuentaDebe.Text) & "','" & Trim(txtCuentaHaber.Text) & "'"

     If (MsgBox("Esta seguro que desea el Porcentaje del Activo Fijo?", vbYesNo, "Consulta")) = vbYes Then
        ExecuteCommandSQL cCONNECT, strSQL
        MsgBox "El Proceso ha terminado satisfactoriamente", vbInformation, "AVISO"
        Unload Me
      End If
       
End Sub

Private Sub txtCuentaDebe_GotFocus()
    SelectionText txtCuentaDebe

End Sub

Private Sub txtCuentaDebe_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 40 Then
      txtCuentaDebe.SetFocus
End If

End Sub

Private Sub txtCuentaDebe_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn And txtCuentaDebe <> "" Then
        If RTrim(txtCuentaDebe.Text) = "" Then
            BUSCA_CUENTACONTABLE_debe 3
        Else
            BUSCA_CUENTACONTABLE_debe 1
        End If
    Else
        If KeyAscii = vbKeyReturn Then
            txtCuentaHaber.SetFocus
        End If
    End If

End Sub

Private Sub txtCuentaDesDebe_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        BUSCA_CUENTACONTABLE_debe 3
    End If
End Sub

Private Sub txtCuentaDesHaber_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        BUSCA_CUENTACONTABLE_haber 3
    End If

End Sub

Private Sub BUSCA_CUENTACONTABLE_haber(Tipo As Integer)
On Error GoTo errx
Dim strSQL  As String

    Select Case Tipo
    Case 1:
        strSQL = "SELECT cod_ctacont as 'Código', des_ctacont as 'Descripción' " & _
                 "FROM CN_PLANCONTABLE WHERE ano= '" & sAno & "' and cod_ctacont  like '" & Trim(txtCuentaHaber.Text) & "%' ORDER BY cod_ctacont "
                
    Case 2, 3:
            strSQL = "SELECT cod_ctacont AS 'Código', " & _
            " des_ctacont as 'Descripción' " & _
            "FROM CN_PLANCONTABLE  " & _
            "WHERE ano= '" & sAno & "' and DES_CTACONT LIKE '%" & Trim(Me.txtCuentaDesHaber.Text) _
            & "%' ORDER BY 2"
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
            codigo = .gexLista.Value(.gexLista.Columns("Código").Index)
            descripcion = .gexLista.Value(.gexLista.Columns("Descripción").Index)
        End If
            
        
        If .gexLista.RowCount > 0 And Not .bCancel Then
            txtCuentaHaber = codigo
            txtCuentaDesHaber = descripcion
            FunctButt2.SetFocus
            codigo = "": descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    
errx:
    errores err.Number
End Sub

Private Sub BUSCA_CUENTACONTABLE_debe(Tipo As Integer)
On Error GoTo errx
Dim strSQL  As String

    Select Case Tipo
    Case 1:
        strSQL = "SELECT cod_ctacont as 'Código', des_ctacont as 'Descripción' " & _
                 "FROM CN_PLANCONTABLE WHERE ano= '" & sAno & "' and cod_ctacont  like '" & Trim(txtCuentaDebe.Text) & "%' ORDER BY cod_ctacont "
                
    Case 2, 3:
            strSQL = "SELECT cod_ctacont AS 'Código', " & _
            " des_ctacont as 'Descripción' " & _
            "FROM CN_PLANCONTABLE  " & _
            "WHERE ano= '" & sAno & "' and DES_CTACONT LIKE '%" & Trim(Me.txtCuentaDesDebe.Text) _
            & "%' ORDER BY 2"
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
            codigo = .gexLista.Value(.gexLista.Columns("Código").Index)
            descripcion = .gexLista.Value(.gexLista.Columns("Descripción").Index)
        End If
            
        
        If .gexLista.RowCount > 0 And Not .bCancel Then
            txtCuentaDebe = codigo
            txtCuentaDesDebe = descripcion
            txtCuentaHaber.SetFocus
            codigo = "": descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    
errx:
    errores err.Number
End Sub

Private Sub txtCuentaHaber_GotFocus()
    SelectionText txtCuentaHaber

End Sub

Private Sub txtCuentaHaber_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 40 Then
      txtCuentaHaber.SetFocus
End If


End Sub

Private Sub txtCuentaHaber_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn And txtCuentaHaber <> "" Then
        If RTrim(txtCuentaHaber.Text) = "" Then
            BUSCA_CUENTACONTABLE_haber 3
        Else
            BUSCA_CUENTACONTABLE_haber 1
        End If
    Else
        If KeyAscii = vbKeyReturn Then
            FunctButt2.SetFocus
        End If
    End If

End Sub

Private Sub txtPorcentaje_GotFocus()
SelectionText txtPorcentaje
End Sub

Private Sub txtPorcentaje_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtCuentaDebe.SetFocus
    Else
    SoloNumeros txtPorcentaje, KeyAscii, True, 3
    End If
End Sub

