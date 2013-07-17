VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmShowAutoDetraccionDetalle 
   Caption         =   "Adicionar Documento"
   ClientHeight    =   2550
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9795
   LinkTopic       =   "Form1"
   ScaleHeight     =   2550
   ScaleWidth      =   9795
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TxtNum_Corre 
      Height          =   495
      Left            =   0
      TabIndex        =   19
      Text            =   "Text1"
      Top             =   2040
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.TextBox txtValorTraccion2 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   8520
      Locked          =   -1  'True
      TabIndex        =   18
      Text            =   "0.00"
      Top             =   1020
      Width           =   1185
   End
   Begin VB.TextBox txtValorTraccion 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   5290
      Locked          =   -1  'True
      TabIndex        =   17
      Text            =   "0.00"
      Top             =   1020
      Width           =   1185
   End
   Begin VB.TextBox inpFec_EmiDoc 
      Alignment       =   2  'Center
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      Locked          =   -1  'True
      TabIndex        =   16
      Text            =   "__/__/____"
      Top             =   1020
      Width           =   1425
   End
   Begin VB.TextBox txtCod_Anexo 
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   4920
      TabIndex        =   1
      Top             =   240
      Width           =   810
   End
   Begin VB.TextBox txtDes_TipDoc 
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   2400
      Locked          =   -1  'True
      TabIndex        =   4
      Top             =   620
      Width           =   2265
   End
   Begin VB.TextBox txtCod_TipDoc 
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   1560
      MaxLength       =   4
      TabIndex        =   3
      Top             =   620
      Width           =   720
   End
   Begin VB.TextBox txtNum_Docum 
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   8040
      MaxLength       =   14
      TabIndex        =   6
      Top             =   600
      Width           =   1680
   End
   Begin VB.TextBox txtSer_Docum 
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   5760
      MaxLength       =   4
      TabIndex        =   5
      Top             =   600
      Width           =   720
   End
   Begin VB.TextBox txtDes_Anexo 
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   5760
      TabIndex        =   2
      Top             =   240
      Width           =   3950
   End
   Begin VB.TextBox txtNum_Ruc 
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   1560
      MaxLength       =   11
      TabIndex        =   0
      Top             =   240
      Width           =   1665
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   795
      Left            =   3720
      TabIndex        =   7
      Top             =   1680
      Width           =   2085
      _ExtentX        =   3678
      _ExtentY        =   1191
      Custom          =   $"frmShowAutoDetraccionDetalle.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin VB.Label Lbl1 
      Caption         =   "Valor Detracción S/."
      Height          =   165
      Index           =   6
      Left            =   3600
      TabIndex        =   15
      Top             =   1040
      Width           =   1515
   End
   Begin VB.Label Lbl1 
      Caption         =   "Valor Detracción USD"
      Height          =   180
      Index           =   7
      Left            =   6850
      TabIndex        =   14
      Top             =   1035
      Width           =   1620
   End
   Begin VB.Label Lbl1 
      Caption         =   "Fecha Emisión :"
      Height          =   255
      Index           =   5
      Left            =   100
      TabIndex        =   13
      Top             =   1040
      Width           =   1335
   End
   Begin VB.Label Lbl1 
      Caption         =   "Codigo Anexo :"
      Height          =   255
      Index           =   1
      Left            =   3600
      TabIndex        =   12
      Top             =   240
      Width           =   1095
   End
   Begin VB.Label Lbl1 
      Caption         =   "Tipo Documento :"
      Height          =   255
      Index           =   2
      Left            =   100
      TabIndex        =   11
      Top             =   635
      Width           =   1335
   End
   Begin VB.Label Lbl1 
      Caption         =   "Documento :"
      Height          =   255
      Index           =   4
      Left            =   6850
      TabIndex        =   10
      Top             =   630
      Width           =   975
   End
   Begin VB.Label Lbl1 
      Caption         =   "R.U.C. :"
      Height          =   255
      Index           =   0
      Left            =   100
      TabIndex        =   9
      Top             =   240
      Width           =   735
   End
   Begin VB.Label Lbl1 
      AutoSize        =   -1  'True
      Caption         =   "Serie"
      Height          =   195
      Index           =   3
      Left            =   5160
      TabIndex        =   8
      Top             =   630
      Width           =   360
   End
End
Attribute VB_Name = "frmShowAutoDetraccionDetalle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim strSQL As String



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GUARDAR"
              
            If MsgBox("Esta seguro de Guardar el registro ??", vbQuestion + vbYesNo + vbDefaultButton2, "Aviso") = vbNo Then Exit Sub
              
        
            Dim Rs As ADODB.Recordset
            
            Set Rs = New Recordset
            If txtCod_Anexo.Text <> "" And txtSer_Docum.Text <> "" And txtNum_Docum.Text <> "" Then
               Rs.Open "exec CN_BUSCA_DATOS_AUTODETRACCION 'P','" & Trim(txtCod_Anexo.Text) & "','" & Trim(txtCod_TipDoc.Text) & "','" & Trim(txtSer_Docum.Text) & "','" & Trim(txtNum_Docum.Text) & "'", cCONNECT, adOpenStatic
               If Not Rs.EOF Then
                  txtSer_Docum.Text = RTrim(Rs("Ser_Docum"))
                  txtNum_Docum.Text = RTrim(Rs("Num_Docum"))
                  inpFec_EmiDoc.Text = RTrim(Rs("Fec_EmiDoc"))
                  txtValorTraccion.Text = RTrim(Rs("Sol_Valor_Detraccion"))
                  txtValorTraccion2.Text = RTrim(Rs("Dol_Valor_Detraccion"))
                  TxtNum_Corre.Text = RTrim(Rs("Num_Corre"))
                  
                  If RTrim(Rs("Flg_Status_Detraccion")) = "N" Then
                     MsgBox "El documento Ingresado no tiene Detracción!!!", vbCritical, "Aviso"
                  Else
                     If RTrim(Rs("Flg_Status_Pago_Detraccion")) = "C" Then
                        If RTrim(Rs("flg_status_AutoDetraccion")) = "S" Then
                            MsgBox "La Auto Detracción ya fue realizada!!!", vbCritical, "Aviso"
                        Else
                            MsgBox "La Detracción ya fue Pagada!!!", vbCritical, "Aviso"
                        End If
                        Exit Sub
                    End If
                    Call Grabar
                  End If
               Else
                  MsgBox "El documento Ingresado no Existe!!!", vbCritical, "Aviso"
                  Call Limpiar
               End If
               Set Rs = Nothing
            End If
        
        Case "SALIR"
            Unload Me
    End Select
End Sub
Private Sub Grabar()
On Error GoTo errx:
Dim sSQL As String


'TxtNum_Corre.Text
sSQL = "UP_MANT_CN_AUTODETRACCION '$','$','$','$','$','$','$'"
sSQL = VBsprintf(sSQL, TxtNum_Corre, "P", txtCod_Anexo.Text, txtCod_TipDoc.Text, txtSer_Docum.Text, txtNum_Docum.Text, vusu)

ExecuteSQL cCONNECT, sSQL
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
frmShowAutoDetraccion.Buscar
Unload Me

Exit Sub
errx:
    errores err.Number
End Sub
Private Sub txtCod_Anexo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       Busca_Anexo 1
       If Trim(txtCod_Anexo.Text) = "" Then
          txtDes_Anexo.SetFocus
       End If
    Else
       Call SoloNumeros(txtCod_Anexo, KeyAscii, False)
    End If
End Sub

Private Sub txtCod_TipDoc_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then

        Set frmBusqGeneral3.oParent = Me
        frmBusqGeneral3.sQuery = "SELECT COD_TIPDOC AS CODIGO, DES_TIPDOC AS DESCRIPCION, Doc_Sunat  FROM CN_TIPOSDOCUM WHERE COD_TIPDOC LIKE '%" & Trim(txtCod_TipDoc.Text) & "%'"
        frmBusqGeneral3.CARGAR_DATOS

        If frmBusqGeneral3.gexLista.RowCount > 1 Then
            frmBusqGeneral3.Show 1
        Else
            Codigo = frmBusqGeneral3.gexLista.Value(frmBusqGeneral3.gexLista.Columns("CODIGO").Index)
            Descripcion = frmBusqGeneral3.gexLista.Value(frmBusqGeneral3.gexLista.Columns("DESCRIPCION").Index)
        End If

        Unload frmBusqGeneral3
        Set frmBusqGeneral3 = Nothing

        If Codigo <> "" Then
            txtCod_TipDoc.Text = Codigo
            txtDes_TipDoc.Text = Descripcion
            txtSer_Docum.SetFocus
                                
        Else
            txtCod_TipDoc.Text = ""
            txtDes_TipDoc.Text = ""
        End If

        Codigo = ""
        Descripcion = ""
        TipoAdd = ""
    Else
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
End Sub

Private Sub txtDes_Anexo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Busca_Anexo 2
    Else
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
End Sub



Private Sub txtNum_Docum_KeyPress(KeyAscii As Integer)
    Dim Rs As ADODB.Recordset
    
    Set Rs = New Recordset
    If KeyAscii = 13 Then
       If txtCod_Anexo.Text <> "" And txtSer_Docum.Text <> "" And txtNum_Docum.Text <> "" Then
          Rs.Open "exec CN_BUSCA_DATOS_AUTODETRACCION 'P','" & Trim(txtCod_Anexo.Text) & "','" & Trim(txtCod_TipDoc.Text) & "','" & Trim(txtSer_Docum.Text) & "','" & Trim(txtNum_Docum.Text) & "'", cCONNECT, adOpenStatic
          If Not Rs.EOF Then
             txtSer_Docum.Text = RTrim(Rs("Ser_Docum"))
             txtNum_Docum.Text = RTrim(Rs("Num_Docum"))
             inpFec_EmiDoc.Text = RTrim(Rs("Fec_EmiDoc"))
             txtValorTraccion.Text = RTrim(Rs("Sol_Valor_Detraccion"))
             txtValorTraccion2.Text = RTrim(Rs("Dol_Valor_Detraccion"))
             
             If RTrim(Rs("Flg_Status_Detraccion")) = "N" Then
                MsgBox "El documento Ingresado no tiene Detracción!!!", vbCritical, "Aviso"
             Else
                If RTrim(Rs("Flg_Status_Pago_Detraccion")) = "C" Then
                   If RTrim(Rs("flg_status_AutoDetraccion")) = "S" Then
                      MsgBox "La Auto Detracción ya fue realizada!!!", vbCritical, "Aviso"
                   Else
                      MsgBox "La Detracción ya fue Pagada!!!", vbCritical, "Aviso"
                   End If
                End If
             End If
          Else
             MsgBox "El documento Ingresado no Existe!!!", vbCritical, "Aviso"
             Call Limpiar
          End If
          Set Rs = Nothing
       End If
    Else
        Call SoloNumeros(txtSer_Docum, KeyAscii, False)
    End If
End Sub

Private Sub txtNum_Ruc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Busca_Ruc
        KeyAscii = 0
        Call Limpiar
        SendKeys "{TAB}"
    End If
End Sub
Sub Busca_Ruc()
    Dim Rs As New ADODB.Recordset

    With frmBusqGeneral3
        Set .oParent = Me
        .sQuery = "select RTRIM(num_ruc) as Ruc, RTRIM(Cod_Anxo) AS Cod_Anxo, rtrim(Des_anexo) as Descripcion From cn_anexoscontables where num_ruc like '" & txtNum_Ruc.Text & "%' and cod_tipanex ='p' order by num_ruc"
    
        .Caption = "Buscar Ruc"
        .CARGAR_DATOS
    
        .gexLista.Columns("Ruc").Width = 1450
        .gexLista.Columns("Cod_anxo").Width = 850
        .gexLista.Columns("Descripcion").Width = 5000
    
        If .gexLista.RowCount > 1 Then
            .Show vbModal

            If Trim(Codigo) <> "" Then
                txtNum_Ruc.Text = Codigo
                txtCod_Anexo.Text = Descripcion
                txtDes_Anexo.Text = TipoAdd

                txtCod_Anexo.SetFocus
                Codigo = "": Descripcion = ""
            Else
                txtNum_Ruc.SetFocus
            End If

        Else
            txtNum_Ruc.Text = .gexLista.Value(.gexLista.Columns("Ruc").Index)
            txtCod_Anexo.Text = .gexLista.Value(.gexLista.Columns("cod_Anxo").Index)
            txtDes_Anexo.Text = .gexLista.Value(.gexLista.Columns("Descripcion").Index)
        
            If RTrim(txtNum_Ruc) = "" Then
                txtNum_Ruc.SetFocus
            End If
        End If

    End With

    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Set Rs = Nothing
End Sub
Sub Busca_Anexo(Tipo As Integer)

    Dim oTipo As New frmBusqGeneral3

    Dim Rs    As New ADODB.Recordset

    Set oTipo.oParent = Me

    If Tipo = 1 Then
        oTipo.sQuery = "select Cod_Anxo as Codigo, Des_Anexo as Descripcion , Num_Ruc as TipoAdd from cn_anexoscontables where cod_tipanex = 'P' AND Cod_Anxo  like '%" & Trim(txtCod_Anexo.Text) & "%'"
    Else
        oTipo.sQuery = "select Cod_Anxo  as Codigo, Des_Anexo as Descripcion , Num_Ruc as TipoAdd from cn_anexoscontables where cod_tipanex = 'P' AND Des_Anexo  like '%" & Trim(txtDes_Anexo.Text) & "%'"
    End If

    oTipo.Caption = "Buscar Anexo"
    oTipo.CARGAR_DATOS

    oTipo.gexLista.Columns("Codigo").Width = 900
    oTipo.gexLista.Columns("Descripcion").Width = 2500

    If oTipo.gexLista.RowCount > 1 Then
        oTipo.Show vbModal
    Else
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
        TipoAdd = oTipo.gexLista.Value(oTipo.gexLista.Columns("TipoAdd").Index)

    End If

    If Trim(Codigo) <> "" Then
        txtCod_Anexo.Text = Codigo
        txtDes_Anexo.Text = Descripcion
        txtNum_Ruc.Text = TipoAdd
    
        Codigo = "": Descripcion = "": TipoAdd = ""
        txtCod_TipDoc.SetFocus
    End If

    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Private Sub Limpiar()
    txtValorTraccion.Text = "0.00"
    txtValorTraccion2.Text = "0.00"
    inpFec_EmiDoc.Text = "__/__/____"
End Sub

Private Sub txtSer_Docum_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And txtSer_Docum.Text <> "" Then
       SendKeys "{TAB}"
    Else
        Call SoloNumeros(txtSer_Docum, KeyAscii, False)
    End If
End Sub
