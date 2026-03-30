'=======================================================================
' UserForm Name: frmAggregate
' Paste this code into the UserForm's code window
'=======================================================================
'
' [Controls to add in the Form Designer - use exact Names below]
'   Type               Name                  Notes
'   ListBox            lstAllSheets
'   ListBox            lstSelectedSheets
'   ComboBox           cboHeaderRow          Style = 2 (DropDownList)
'   ListBox            lstHeaders
'   ListBox            lstSelectedHeaders
'   CommandButton      btnAddAllSheets       Caption = ">> Add All"
'   CommandButton      btnRemoveSheet        Caption = "< Remove"
'   CommandButton      btnAddAllHeaders      Caption = ">> Add All"
'   CommandButton      btnRemoveHeader       Caption = "< Remove"
'   CommandButton      btnOK                 Caption = "OK"
'   CommandButton      btnClose              Caption = "Close"
'=======================================================================

Option Explicit

' -----------------------------------------------------------------------
'  Initialize
' -----------------------------------------------------------------------
Private Sub UserForm_Initialize()

    Me.Caption = "Data Aggregation Settings"

    ' Populate header row combo (1 to 10)
    Dim i As Integer
    For i = 1 To 10
        cboHeaderRow.AddItem CStr(i)
    Next i
    cboHeaderRow.Value = "1"

    ' Load all sheet names into lstAllSheets
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        lstAllSheets.AddItem ws.Name
    Next ws

End Sub


'=======================================================================
'  Section 1 : Sheet Selection
'=======================================================================

' lstAllSheets DblClick -> add to lstSelectedSheets
Private Sub lstAllSheets_DblClick(ByVal Cancel As MSForms.ReturnBoolean)

    If lstAllSheets.ListIndex = -1 Then Exit Sub

    Dim sheetName As String
    sheetName = lstAllSheets.Value

    If SheetAlreadySelected(sheetName) Then
        MsgBox "[" & sheetName & "] is already selected.", vbInformation, "Duplicate"
        Exit Sub
    End If

    lstSelectedSheets.AddItem sheetName

End Sub

' Check if sheet is already in lstSelectedSheets
Private Function SheetAlreadySelected(sheetName As String) As Boolean
    Dim i As Integer
    For i = 0 To lstSelectedSheets.ListCount - 1
        If lstSelectedSheets.List(i) = sheetName Then
            SheetAlreadySelected = True
            Exit Function
        End If
    Next i
End Function

' btnAddAllSheets -> add ALL sheets from lstAllSheets (skip duplicates)
Private Sub btnAddAllSheets_Click()
    If lstAllSheets.ListCount = 0 Then Exit Sub
    Dim i As Integer
    For i = 0 To lstAllSheets.ListCount - 1
        Dim sName As String
        sName = lstAllSheets.List(i)
        If Not SheetAlreadySelected(sName) Then
            lstSelectedSheets.AddItem sName
        End If
    Next i
End Sub

' btnRemoveSheet -> remove selected item from lstSelectedSheets
Private Sub btnRemoveSheet_Click()
    If lstSelectedSheets.ListIndex = -1 Then
        MsgBox "Please select a sheet to remove.", vbExclamation, "Notice"
        Exit Sub
    End If
    lstSelectedSheets.RemoveItem lstSelectedSheets.ListIndex
    lstHeaders.Clear
End Sub


'=======================================================================
'  Section 2 : Header Selection
'=======================================================================

' lstSelectedSheets Click -> reload header list
Private Sub lstSelectedSheets_Click()
    If lstSelectedSheets.ListIndex = -1 Then Exit Sub
    Call LoadHeaders
End Sub

' cboHeaderRow Change -> refresh header list
Private Sub cboHeaderRow_Change()
    If lstSelectedSheets.ListIndex >= 0 Then
        Call LoadHeaders
    End If
End Sub

' Read header row from the selected sheet and populate lstHeaders
Private Sub LoadHeaders()

    lstHeaders.Clear

    If cboHeaderRow.Value = "" Then
        MsgBox "Please select a header row number.", vbExclamation, "Notice"
        Exit Sub
    End If

    Dim sheetName  As String
    Dim headerRow  As Integer
    Dim ws         As Worksheet

    sheetName = lstSelectedSheets.Value
    headerRow = CInt(cboHeaderRow.Value)

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0

    If ws Is Nothing Then
        MsgBox "Sheet not found: [" & sheetName & "]", vbExclamation, "Error"
        Exit Sub
    End If

    Dim lastCol As Long
    lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column

    Dim c       As Long
    Dim cellVal As String
    For c = 1 To lastCol
        cellVal = Trim(CStr(ws.Cells(headerRow, c).Value))
        If cellVal <> "" Then
            lstHeaders.AddItem cellVal
        End If
    Next c

    If lstHeaders.ListCount = 0 Then
        MsgBox "No headers found in row " & headerRow & ".", vbInformation, "Notice"
    End If

End Sub

' lstHeaders DblClick -> add to lstSelectedHeaders
Private Sub lstHeaders_DblClick(ByVal Cancel As MSForms.ReturnBoolean)

    If lstHeaders.ListIndex = -1 Then Exit Sub

    Dim headerName As String
    headerName = lstHeaders.Value

    If HeaderAlreadySelected(headerName) Then
        MsgBox "[" & headerName & "] is already added.", vbInformation, "Duplicate"
        Exit Sub
    End If

    lstSelectedHeaders.AddItem headerName

End Sub

' Check if header is already in lstSelectedHeaders
Private Function HeaderAlreadySelected(headerName As String) As Boolean
    Dim i As Integer
    For i = 0 To lstSelectedHeaders.ListCount - 1
        If lstSelectedHeaders.List(i) = headerName Then
            HeaderAlreadySelected = True
            Exit Function
        End If
    Next i
End Function

' btnAddAllHeaders -> add ALL headers from lstHeaders (skip duplicates)
Private Sub btnAddAllHeaders_Click()
    If lstHeaders.ListCount = 0 Then Exit Sub
    Dim i As Integer
    For i = 0 To lstHeaders.ListCount - 1
        Dim hName As String
        hName = lstHeaders.List(i)
        If Not HeaderAlreadySelected(hName) Then
            lstSelectedHeaders.AddItem hName
        End If
    Next i
End Sub

' btnRemoveHeader -> remove selected item from lstSelectedHeaders
Private Sub btnRemoveHeader_Click()
    If lstSelectedHeaders.ListIndex = -1 Then
        MsgBox "Please select a header to remove.", vbExclamation, "Notice"
        Exit Sub
    End If
    lstSelectedHeaders.RemoveItem lstSelectedHeaders.ListIndex
End Sub


'=======================================================================
'  Buttons
'=======================================================================

' OK -> validate then run aggregation
Private Sub btnOK_Click()

    If lstSelectedSheets.ListCount = 0 Then
        MsgBox "Please select at least one sheet.", vbExclamation, "Notice"
        Exit Sub
    End If

    If lstSelectedHeaders.ListCount = 0 Then
        MsgBox "Please select at least one header.", vbExclamation, "Notice"
        Exit Sub
    End If

    ' Collect selections into arrays
    Dim arrSheets()  As String
    Dim arrHeaders() As String
    Dim i As Integer

    ReDim arrSheets(lstSelectedSheets.ListCount - 1)
    For i = 0 To UBound(arrSheets)
        arrSheets(i) = lstSelectedSheets.List(i)
    Next i

    ReDim arrHeaders(lstSelectedHeaders.ListCount - 1)
    For i = 0 To UBound(arrHeaders)
        arrHeaders(i) = lstSelectedHeaders.List(i)
    Next i

    Dim headerRow As Integer
    headerRow = CInt(cboHeaderRow.Value)

    Unload Me

    Call RunAggregation(arrSheets, arrHeaders, headerRow)

End Sub

' Close button
Private Sub btnClose_Click()
    Unload Me
End Sub
