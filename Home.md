Welcome to the VBA wiki!

Import assignments Schema:
Private Sub importScheme_Click()
On Error GoTo SubError
    
    Const fName As String = "N:\my project excel access\testVBA1.xlsm"
    
    Dim cnn As ADODB.Connection
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    Dim Inserts As Long
    Dim SalesUpdates As Long
    Dim PriceUpdates As Long
    Dim SQL As String
    
    'indicate users about progress
    DoCmd.Hourglass True
    txtResultsScheme = ""
    DoEvents
    
    'Open conn to spreadsheet
    Set cnn = New ADODB.Connection
    With cnn
        .Provider = "Microsoft.ACE.OLEDB.12.0"
        .ConnectionString = "Data Source=" & fName & ";" & _
        "Extended Properties=""Excel 12.0 Xml;HDR=Yes;"";"
        
        .Open
        
    End With
    
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = cnn
    cmd.CommandType = adCmdText
    Set rs = New ADODB.Recordset
    
   'Query worksheet
    SQL = "SELECT ASSESSMENT, [MAX GRADE], [WEIGHT(%)] FROM [Scheme2$B8:D] "
    
    
    
    cmd.CommandText = SQL
    rs.CursorLocation = adUseClient
    rs.CursorType = adOpenStatic
    rs.LockType = adLockReadOnly
    rs.Open cmd
    
   
    
    'Update DB
    Do Until rs.EOF
        If IsNull(rs![WEIGHT(%)]) Or rs![WEIGHT(%)] = "" Then
            ' long issue somehow
       
            GoTo GetNext
        End If
        
      
                SQL = "INSERT INTO tblScheme "
                SQL = SQL & " (Assignment, [MAX GRADE], [WEIGHT(%)]) VALUES ('" & _
                Nz(rs!ASSESSMENT, "assess name") & "', " & Nz(rs![MAX GRADE], 100) & ", " & Nz(rs![WEIGHT(%)], 100) * 100 & ") "
                
              
                
                CurrentDb.Execute SQL, dbFailOnError
                SalesUpdates = SalesUpdates + 1
            


    
    
GetNext:
    rs.MoveNext
    Loop

    txtResults = "Update complete. " & vbCrLf & "New Parts: _ " & _
    "Sale Price Updates: " & SalesUpdates
    
    
SubExit:
On Error Resume Next
    DoCmd.Hourglass False
    
    If Not cmd Is Nothing Then
        Set cmd = Nothing
    End If
    
    If Not cnn Is Nothing Then
        cnn.Close
        Set cnn = Nothing
    End If
    Set rs = Nothing
    
    Exit Sub
    
SubError:
    MsgBox "Error Number" & Err.Number & " = " & Err.Description, vbCritical + vbOKOnly, _
    "An Error occured"
    GoTo SubExit
    
    
End Sub