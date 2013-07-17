Attribute VB_Name = "Module2"
Public eTRegistro As String
Dim strSQL As String
Public eNewReg As Boolean
Public eIndiceMes As Integer
Public eAno As String
Public eMes1 As String
Public eMes2 As String
Public Formulario As Form
Public Consulta As String
Public eProcedimiento As String
Public eRRs As ADODB.Recordset


Public Function Formato_Moneda(ByVal tecla As Integer)
    
    Select Case tecla
        Case 48 To 57, 8, 46, 13    '44
            KeyAscii = tecla
        Case Else
            KeyAscii = 0
    End Select
    
    Formato_Moneda = KeyAscii
    
End Function

Public Sub Anno(ByVal combo As ComboBox)
Dim a As Double
Dim Posi As Double

combo.Clear

For a = 2015 To 2030
    combo.AddItem a
    If a = Year(Date) Then
         Posi = a
    End If
Next
combo.Text = Posi

End Sub

Public Sub Mes_Anno(ByVal combo As ComboBox)
Dim M As Integer
Dim MES As String

combo.Clear
For M = 1 To 12
    combo.AddItem UCase(MonthName(M))
    If UCase(MonthName(M)) = UCase(MonthName(Month(Date))) Then
         MES = UCase(MonthName(M))
    End If
Next
combo.Text = MES

End Sub

Public Sub Buscar_Dato_Combo(ByVal Ncharter As Integer, ByVal combo As ComboBox, ByVal Cade As String)
Dim i As Integer
Dim Posic As Integer
        For i = 0 To combo.ListCount - 1
            If Trim(Cade) = Trim(Left(combo.List(i), Ncharter)) Then
                Posic = i
                Exit For
            End If
        Next
        combo.ListIndex = i
End Sub

Public Sub Carga_EstadoOPeracion(ByVal combo As ComboBox)
strSQL = "SELECT CodEO, Descripcion FROM Cn_PLE_EstadoOperacion ORDER BY CodEO"
Call LlenaCombo(combo, strSQL, cCONNECT)
combo.ListIndex = 0
End Sub
Public Sub Carga_TblaCon2Campos(ByVal combo As ComboBox, ByVal Tabla As String, ByVal Campo1 As String, ByVal Campo2 As String)
strSQL = "SELECT " + Campo1 + ", " + Campo2 + " FROM " + Tabla + " where " + Campo1 + "<>'' ORDER BY 1"
Call LlenaCombo(combo, strSQL, cCONNECT)
combo.ListIndex = 0
End Sub
Public Sub Carga_TblaCon2CamposB(ByVal combo As ComboBox, ByVal Tabla As String, ByVal Campo1 As String, ByVal Campo2 As String, ByVal Condicion As String)
strSQL = "SELECT " + Campo1 + ", " + Campo2 + " FROM " + Tabla + " where " + Condicion + " ORDER BY 1"
Call LlenaCombo(combo, strSQL, cCONNECT)
combo.ListIndex = 0
End Sub

Public Sub Selecciona_Control(ByVal Control1 As TextBox)
    Control1.SelStart = 0
    Control1.SelLength = Len(Control1.Text)
    Control1.SetFocus
End Sub

Public Function Numeros(ByVal tecla As Integer)
    Select Case tecla
        Case 48 To 57, 8, 13
            KeyAscii = tecla
        Case Else
            KeyAscii = 0
    End Select
    
    Numeros = KeyAscii
End Function
Public Function Numeros_Con_Decimales(ByVal tecla As Integer)
    Select Case tecla
        Case 48 To 57, 46, 8, 13
            KeyAscii = tecla
        Case Else
            KeyAscii = 0
    End Select
    
    Numeros_Con_Decimales = KeyAscii
End Function

Public Function Letras(ByVal tecla As Integer)
    Select Case tecla
        Case 65 To 90, 8, 13, 32
            KeyAscii = tecla
        Case 97 To 122
            KeyAscii = tecla - 32
        Case Else
            KeyAscii = 0
    End Select
    
    Letras = KeyAscii
End Function

Public Function Mayuscula_Numeros(ByVal tecla As Integer)
    Select Case tecla
        Case 65 To 90, 8, 13, 32
            KeyAscii = tecla
        Case 97 To 122
            KeyAscii = tecla - 32
        Case 48 To 57
            KeyAscii = tecla
        Case Else
            KeyAscii = 0
    End Select
    
    Mayuscula_Numeros = KeyAscii
End Function


Public Function valida_letras(ByVal tecla As Integer)
 valida_letras = Asc(StrConv(Chr$(tecla), vbUpperCase))
End Function


Public Sub Limpiar(ByVal Formulario As Form)
For Each c In Formulario
    If TypeName(c) = "TextBox" Then 'MsgBox c.Text
        c.Text = ""
    End If
Next
End Sub

Public Sub CargarDatos(ByVal Procedimiento As String, ByVal Ano As String, ByVal MES As String, ByVal Grilla As GridEx)
 On Error GoTo SALTO_ERROR
    Dim sSQL As String
'    Dim oGroup As GridEX20.JSGroup
'    Dim oFormat As JSFormatStyle
'    Dim TipMoneda As String
    
    sSQL = Procedimiento & " '" & Ano & "','" & MES & "'"
    
        Set Grilla.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)
    
    Exit Sub
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, "Error"
End Sub

Public Function ValidandoTextBox(ByVal Formulario As Form) As Boolean
Dim Resul As Boolean
Resul = True
    For Each c In Formulario
        If TypeName(c) = "TextBox" Then 'MsgBox c.Text
        'If c.Tag = "tx" Then 'MsgBox c.Text
            If Trim(c.Text) = "" And Right(c.Name, 1) <> "_" Then
                If c.Enabled = True Then
                    MsgBox "No Ingreso Información", vbCritical, "Validación"
                    Call Selecciona_Control(c)
                    Resul = False
                    Exit For
                End If
            End If
        End If
    Next
        
    ValidandoTextBox = Resul
End Function

Public Sub BuscaMes_Combo(ByVal combo As ComboBox, ByVal dato As String)
Dim Index As Integer

    Select Case dato
        Case "01": Index = 0
        Case "02": Index = 1
        Case "03": Index = 2
        Case "04": Index = 3
        Case "05": Index = 4
        Case "06": Index = 5
        Case "07": Index = 6
        Case "08": Index = 7
        Case "09": Index = 8
        Case "10": Index = 9
        Case "11": Index = 10
        Case "12": Index = 11
    End Select
    combo.ListIndex = Index

End Sub
Public Function Indice_Mes(ByVal dato As String) As Integer
Dim Index As Integer

    Select Case dato
        Case "01": Index = 0
        Case "02": Index = 1
        Case "03": Index = 2
        Case "04": Index = 3
        Case "05": Index = 4
        Case "06": Index = 5
        Case "07": Index = 6
        Case "08": Index = 7
        Case "09": Index = 8
        Case "10": Index = 9
        Case "11": Index = 10
        Case "12": Index = 11
    End Select
    Indice_Mes = Index
End Function


Public Sub Formato_2Decimales(ByVal texto As TextBox)
    texto.Text = Format(texto, "###,###.#0")
End Sub

Public Function Suma_2Valores(ByVal valor1 As TextBox, ByVal Valor2 As TextBox) As Double
    Suma_2Valores = CDbl(valor1.Text) + CDbl(Valor2.Text)
End Function

Public Sub CargarDatos2(ByVal Procedimiento As String, ByVal Ano As String, ByVal MES As String, ByVal CONDI3 As String, ByVal CONDI4 As String, ByVal CONDI5 As String, ByVal CONDI6 As String, ByVal Grilla As GridEx)

 On Error GoTo SALTO_ERROR
    Dim sSQL As String
'    Dim oGroup As GridEX20.JSGroup
'    Dim oFormat As JSFormatStyle
'    Dim TipMoneda As String
    
    sSQL = Procedimiento & " '" & Ano & "','" & MES & "','" & CONDI3 & "','" & CONDI4 & "','" & CONDI5 & "','" & CONDI6 & "'"
    
        Set Grilla.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)
    
    Exit Sub
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, "Error"
End Sub

Public Function DevuelveLetra(ByVal Num As Integer) As String
Dim Letra As String
'Num = Num - 1
    Select Case Num
        Case "1": Letra = "A"
        Case "2": Letra = "B"
        Case "3": Letra = "C"
        Case "4": Letra = "D"
        Case "5": Letra = "E"
        Case "6": Letra = "F"
        Case "7": Letra = "G"
        Case "8": Letra = "H"
        Case "9": Letra = "I"
        Case "10": Letra = "J"
        Case "11": Letra = "K"
        Case "12": Letra = "L"
        Case "13": Letra = "M"
        Case "14": Letra = "N"
        Case "15": Letra = "O"
        Case "16": Letra = "P"
        Case "17": Letra = "Q"
        Case "18": Letra = "R"
        Case "19": Letra = "S"
        Case "20": Letra = "T"
        Case "21": Letra = "U"
        Case "22": Letra = "V"
        Case "23": Letra = "W"
        Case "24": Letra = "X"
        Case "25": Letra = "Y"
        Case "26": Letra = "Z"
      End Select
    DevuelveLetra = Letra
End Function

Public Sub CargarDatos3(ByVal Procedimiento As String, ByVal Ano As String, ByVal MES As String, ByVal MESF As String, ByVal Grilla As GridEx)
 On Error GoTo SALTO_ERROR
    Dim sSQL As String
    
    sSQL = Procedimiento & " '" & Ano & "','" & MES & "','" & MESF & "'"
    
        Set Grilla.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)
    
    Exit Sub
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, "Error"
End Sub

Public Sub Exportar_Excel(ByVal Procedure As String, ByVal Ano As String, ByVal M1 As String, ByVal Titulo As String)
On Error GoTo hand
Dim oo As Object
Dim Ruta As String
Dim rsExportar As ADODB.Recordset

    strSQL = Procedure & " '" & Ano & "','" & M1 & "'"
    Set rsExportar = CargarRecordSetDesconectado(strSQL, cCONNECT)
     
    Ruta = App.Path & "\RptLista.xlt"
    Screen.MousePointer = 11
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", Titulo, rsExportar, vemp
    Set oo = Nothing
    Screen.MousePointer = 0
Exit Sub
hand:
    Screen.MousePointer = 0
    ErrorHandler err, "Reporte"
    Set oo = Nothing
End Sub

Public Function Devuelve_DescriCtaContable(ByVal Ano As String, ByVal Cta As String)
Dim sSQL As String
Dim Descri As String
        Descri = ""
                    sSQL = "SELECT COD_CTACONT as 'Código', DES_CTACONT as 'Descripción' FROM CN_PLANCONTABLE WHERE ANO = '" & Ano & "' AND LEFT(COD_CTACONT,2) IN('41') AND COD_CTACONT = '" & Cta & "' ORDER BY COD_CTACONT"
                    Set eRRs = New ADODB.Recordset
                    Set eRRs = CargarRecordSetDesconectado(sSQL, cCONNECT)
    
                    If Not eRRs.EOF Then
                         Descri = UCase(Trim(eRRs!Descripción))
                    End If
                    
                    Devuelve_DescriCtaContable = Descri
End Function
