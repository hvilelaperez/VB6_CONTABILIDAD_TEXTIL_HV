VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmDatos 
   Caption         =   "Información"
   ClientHeight    =   6000
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   6795
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   6000
   ScaleWidth      =   6795
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkOk 
      Height          =   360
      Left            =   2190
      TabIndex        =   4
      Top             =   5490
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.TextBox txtEdit 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      Height          =   315
      Left            =   150
      TabIndex        =   1
      Top             =   6480
      Visible         =   0   'False
      Width           =   1230
   End
   Begin MSFlexGridLib.MSFlexGrid grdDatos 
      Height          =   5250
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6780
      _ExtentX        =   11959
      _ExtentY        =   9260
      _Version        =   393216
      Rows            =   1
      Cols            =   0
      FixedCols       =   0
      BackColorBkg    =   16777215
      AllowBigSelection=   0   'False
      ScrollTrack     =   -1  'True
      FocusRect       =   0
      GridLines       =   0
      SelectionMode   =   1
      AllowUserResizing=   3
   End
   Begin FunctionsButtons.FunctButt acbForm 
      Height          =   480
      Left            =   2340
      TabIndex        =   5
      Top             =   5370
      Width           =   2130
      _ExtentX        =   3757
      _ExtentY        =   847
      Custom          =   "7~0~ACEPTAR~True~True~&Aceptar~0~0~4~~0~True~False~&Ok~~8~0~CANCELAR~True~True~&Cancelar~0~0~3~~0~False~True~&Cancel~"
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   450
      ControlSeparator=   80
   End
   Begin VB.Label lblValue 
      Alignment       =   1  'Right Justify
      BackColor       =   &H8000000E&
      BorderStyle     =   1  'Fixed Single
      Height          =   300
      Left            =   1215
      TabIndex        =   3
      Top             =   5460
      Visible         =   0   'False
      Width           =   930
   End
   Begin VB.Label lblCaption 
      Caption         =   "Label1"
      Height          =   420
      Left            =   90
      TabIndex        =   2
      Top             =   5475
      Visible         =   0   'False
      Width           =   1080
   End
End
Attribute VB_Name = "frmDatos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
#Const Desing = True
'
Option Explicit
Public oParent As Object
Private vBuffer As Variant
Private obj As Object
Private bEdit As Boolean
Public OK  As Boolean
Private bSel As Boolean
Public DataFound As Boolean
Public Event BeforeChangeText(ByVal iRow As Long, ByVal iCol As Long, ByRef Value As Variant)
Public Event Click()
Public Event DblClick()
Private Sub BuffToGrid(grdControl As MSFlexGrid)
Dim iNro As Integer
Dim iFils, iCols As Integer
Dim i, j As Integer
Dim tRow, tCol As Integer
Dim Value As Variant
If IsEmpty(vBuffer) = False Then
 DataFound = True
 grdControl.Redraw = False
 tRow = grdControl.Row
 tCol = grdControl.Col
 iFils = UBound(vBuffer, 2)
 iCols = UBound(vBuffer, 1)
 grdControl.Cols = iCols + 1
 For i = 0 To iFils
  grdControl.AddItem ""
  grdControl.Row = grdControl.Rows - 1
  For j = 0 To iCols
   Value = vBuffer(j, i)
   RaiseEvent BeforeChangeText(i, j, Value)
   grdControl.Col = j: grdControl.Text = "" & Value 'vBuffer(j, i)
  Next j
 Next i
 grdControl.Row = tRow
 If bEdit = False Then
  grdControl.Col = 0
  grdControl.ColSel = grdControl.Cols - 1
 Else
  grdControl.Col = tCol
 End If
 grdControl.Redraw = True
Else
 Set obj = Nothing
End If
End Sub

Public Property Set RefObject(ByRef mobj As Object)
 Set obj = mobj
End Property
Public Property Get RefObject() As Object
 Set RefObject = obj
End Property

Public Property Get Buffer() As Variant
 Buffer = vBuffer
End Property

Public Property Let Buffer(vValue As Variant)
 vBuffer = vValue
 BuffToGrid grdDatos
 'If Not (RefObject Is Nothing) Then
 '   Set RefObject = Nothing
 'End If
End Property
Public Property Let Edit(ByVal mEdit As Boolean)
bEdit = mEdit
If bEdit = True Then
 grdDatos.SelectionMode = flexSelectionFree
Else
 grdDatos.SelectionMode = flexSelectionByRow
End If
End Property
Public Property Get Edit() As Boolean
Edit = bEdit
End Property

Public Property Let FormatString(ByVal sFormatString As String)
grdDatos.FormatString = sFormatString
End Property
Public Property Get FormatString() As String
 FormatString = grdDatos.FormatString
End Property
Public Property Let ColumnWidths(vColumnWidths As Variant)
Dim iCols As Integer
Dim i As Integer
iCols = UBound(vColumnWidths) + 1
If iCols > grdDatos.Cols Then
 grdDatos.Cols = iCols
End If
For i = 0 To iCols - 1
 grdDatos.ColWidth(i) = vColumnWidths(i)
Next i
End Property


Private Sub acbForm_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
If Index = 0 Then
 Me.OK = True
Else
 Me.OK = False
End If
Me.Hide
End Sub


Private Sub chkOk_Click()
    oParent.OK
    acbForm_ActionClick 1, 0, ""
End Sub

Private Sub Form_DblClick()

RaiseEvent DblClick
#If Desing Then
Dim i As Integer
Dim sprint As String
Debug.Print Me.Name & ".Left = " & Me.Left
Debug.Print Me.Name & ".Top = " & Me.Top
Debug.Print Me.Name & ".Width = " & Me.Width
Debug.Print Me.Name & ".Height = " & Me.Height
sprint = Me.Name & ".ColumnWidths = Array("
For i = 0 To Me.grdDatos.Cols - 1
 If i > 0 Then
  sprint = sprint & ","
 End If
 sprint = sprint & Me.grdDatos.ColWidth(i)
Next i
sprint = sprint & ")"
Debug.Print sprint
#End If

End Sub

Private Sub Form_Load()
 Edit = False
End Sub
Public Function Data(ByVal Row As Long, ByVal Col As Long) As Variant
Dim tRow, tCol As Integer
tRow = grdDatos.Row
tCol = grdDatos.Col
If Row > grdDatos.Rows Or Col > grdDatos.Cols Then
 Data = Empty
 Exit Function
Else
 grdDatos.Row = Row
 grdDatos.Col = Col
 Data = grdDatos.Text
 grdDatos.Row = tRow
 grdDatos.Col = tCol
End If
End Function
Public Function TextArray(ByVal Index As Long) As Variant
If Index < grdDatos.Cols Then
 grdDatos.Col = Index
 TextArray = grdDatos.Text
Else
 TextArray = Empty
End If
End Function
Public Function TextMatrix(ByVal Row As Long, ByVal Col As Long)
 TextMatrix = grdDatos.TextMatrix(Row, Col)
End Function

Private Sub Form_Resize()
Dim tHeight As Integer
grdDatos.Left = 0
grdDatos.Top = 0
tHeight = Me.ScaleHeight - Me.acbForm.Height * 2
If tHeight < acbForm.Height * 2 Then
 tHeight = acbForm.Height * 2
 Me.Height = tHeight * 3
Else
 grdDatos.Height = tHeight
 grdDatos.Width = Me.ScaleWidth
 acbForm.Top = grdDatos.Height + ((Me.ScaleHeight - grdDatos.Height) - acbForm.Height) / 2
 acbForm.Left = ((Me.ScaleWidth) - acbForm.Width) / 2
End If
End Sub
Public Sub HeaderClick(ByVal mCol As Long)
Dim tCol As Long
Dim tColSel As Long

If grdDatos.ColSel <> -1 Then
    tCol = grdDatos.Col
    tColSel = grdDatos.ColSel

    grdDatos.Col = mCol
    grdDatos.Sort = flexSortGenericAscending

    grdDatos.Col = tCol
    grdDatos.ColSel = tColSel
End If
End Sub
Private Sub grdDatos_Click()
If grdDatos.MouseRow < grdDatos.FixedRows Then
 HeaderClick grdDatos.MouseCol
End If
End Sub

Private Sub grdDatos_DblClick()
RaiseEvent DblClick
If bEdit = True Then
 GridEdit Asc(" ")
Else
 If grdDatos.Row > 0 Then
  acbForm_ActionClick 0, 0, "none"
 End If
End If
End Sub

Private Sub grdDatos_KeyPress(KeyAscii As Integer)
If bEdit = False Then
 Select Case KeyAscii
  Case vbKeyReturn
     acbForm_ActionClick 0, 0, "KeyPress"
  Case vbKeyEscape
     acbForm_ActionClick 1, 0, "KeyPress"
 End Select
Else
 GridEdit KeyAscii
End If
End Sub

Sub GridEdit(KeyAscii As Integer)
If bEdit = True Then
 txtEdit.FontName = grdDatos.FontName
 txtEdit.FontSize = grdDatos.FontSize
 Select Case KeyAscii
 Case 0 To Asc(" ")
  txtEdit = grdDatos.Text
  bSel = True
 Case Else
  txtEdit = Chr(KeyAscii)
  txtEdit.SelStart = 1
  bSel = False
 End Select
 'position the edit box
 txtEdit.Left = grdDatos.CellLeft + grdDatos.Left
 txtEdit.Top = grdDatos.CellTop + grdDatos.Top
 txtEdit.Width = grdDatos.CellWidth
 txtEdit.Height = grdDatos.CellHeight
 txtEdit.Visible = True
 txtEdit.SetFocus
End If
End Sub

Private Sub grdDatos_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 34 Then
  If Not (obj Is Nothing) Then
   vBuffer = obj.GetRows()
   Call BuffToGrid(grdDatos)
  End If
 End If
End Sub

Private Sub txtEdit_GotFocus()
If bSel = True Then
 txtEdit.SelStart = 0
 txtEdit.SelLength = Len(txtEdit.Text)
End If
End Sub

Private Sub txtEdit_KeyDown(KeyCode As Integer, Shift As Integer)
Select Case KeyCode
Case vbKeyEscape
 txtEdit.Visible = False
 grdDatos.SetFocus
Case vbKeyReturn
 grdDatos.Text = txtEdit.Text
 txtEdit.Visible = False
 grdDatos.SetFocus
Case vbKeyDown
 txtEdit.Visible = False
 grdDatos.Text = txtEdit.Text
 grdDatos.SetFocus
 DoEvents
 If grdDatos.Row < grdDatos.Rows - 1 Then
  grdDatos.Row = grdDatos.Row + 1
 End If
Case vbKeyUp
 txtEdit.Visible = False
 grdDatos.Text = txtEdit.Text
 grdDatos.SetFocus
 DoEvents
 If grdDatos.Row > grdDatos.FixedRows Then
  grdDatos.Row = grdDatos.Row - 1
 End If
End Select
End Sub
Private Sub txtEdit_KeyPress(KeyAscii As Integer)
 If KeyAscii = vbKeyReturn Then KeyAscii = 0
End Sub

Private Sub txtEdit_LostFocus()
 txtEdit.Visible = False
End Sub
