Private Sub Form_Load()
    On Error GoTo ErrorHandler
    
    Dim htmlPath As String
    htmlPath = "https://msaccess/" & Application.CurrentProject.Path & "\test.html"
    
    ' Display path in label
    Me.label1.Caption = htmlPath
    
    ' Navigate to the HTML file
    Me.Webbrowser.Navigate htmlPath
    Exit Sub
    
ErrorHandler:
    MsgBox "Error: " & Err.Description & " (Error " & Err.Number & ")"
End Sub

Private Sub Webbrowser_DocumentComplete(URL As Variant)
    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset("SELECT testId, testName FROM testTable")
    
    Dim jsData As String
    jsData = "["
    
    Do While Not rs.EOF
        jsData = jsData & "{ id: " & rs!testId & ", name: """ & Replace(rs!testName, """", """""") & """ },"
        rs.MoveNext
    Loop
    
    If Len(jsData) > 1 Then
        jsData = Left(jsData, Len(jsData) - 1)
    End If
    jsData = jsData & "]"
    
    rs.Close
    Set rs = Nothing
    
    Dim sCmd As String
    sCmd = "updateSelectOptions(" & jsData & ");"
    Me.Webbrowser.ExecuteJavascript sCmd
End Sub

Private Sub Webbrowser_Click()
    Dim selectedValue As String
    selectedValue = Me.Webbrowser.RetrieveJavascriptValue("document.getElementById('testSelect').value")
    
    If selectedValue <> "" Then
        ' Only get text if there's an actual selection
        Dim selectedText As String
        selectedText = Me.Webbrowser.RetrieveJavascriptValue("document.getElementById('testSelect').options[document.getElementById('testSelect').selectedIndex].text")
        Me.Tag = selectedValue + "|" + selectedText
    Else
        Me.Tag = ""  ' Clear tag when no selection
    End If
End Sub

Private Sub button1_Click()
    If Me.Tag <> "" Then
        Dim parts() As String
        parts = Split(Me.Tag, "|")
        MsgBox "Selected: " & parts(1)
    Else
        MsgBox "No selection made"
    End If
End Sub

Private Sub RefreshSelectData()
    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset("SELECT testId, testName FROM testTable")
    
    Dim jsData As String
    jsData = "["
    
    Do While Not rs.EOF
        jsData = jsData & "{ id: " & rs!testId & ", name: """ & Replace(rs!testName, """", """""") & """ },"
        rs.MoveNext
    Loop
    
    If Len(jsData) > 1 Then
        jsData = Left(jsData, Len(jsData) - 1)
    End If
    jsData = jsData & "]"
    
    rs.Close
    Set rs = Nothing
    
    ' Execute the update function with new data
    Dim sCmd As String
    sCmd = "updateSelectOptions(" & jsData & ");"
    Me.Webbrowser.ExecuteJavascript sCmd
End Sub

Private Sub button2_Click()
    RefreshSelectData
End Sub
