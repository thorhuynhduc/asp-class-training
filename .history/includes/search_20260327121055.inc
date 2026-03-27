<%
'===================================================
' File: search.inc
' Helper functions for search functionality
'===================================================

' Function to call stored procedure sp_SearchArticles
Function SearchArticles(q, tags, authorId, startDate, endDate, pageSize, lastId, sortBy, sortDir)
    Dim conn, cmd, rs, articles, count, result, errorMsg, debugSqlEnabled
    Set articles = Server.CreateObject("Scripting.Dictionary")
    Set result = Server.CreateObject("Scripting.Dictionary")
    errorMsg = ""
    debugSqlEnabled = (Request.QueryString("debug_sql") = "1")
    On Error Resume Next
    Set conn = GetConnection()
    If conn Is Nothing Then
        errorMsg = "Database connection error"
        result.Add "error", errorMsg
        Set SearchArticles = result
        Exit Function
    End If
    ' Validate and set defaults
    If pageSize = "" Or Not IsNumeric(pageSize) Then pageSize = 20
    pageSize = CInt(pageSize)
    If pageSize < 1 Then pageSize = 20
    If pageSize > 200 Then pageSize = 200
    If lastId = "" Or Not IsNumeric(lastId) Then 
        lastId = 0
    Else
        lastId = CLng(lastId)
    End If
    If sortBy = "" Then sortBy = "date"
    If sortDir = "" Then sortDir = "DESC"
    ' Whitelist sort_by to prevent SQL injection
    Dim validSortBy
    validSortBy = Array("date", "title", "author")
    If Not IsInArray(sortBy, validSortBy) Then
        sortBy = "date"
    End If
    Set cmd = Server.CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = "dbo.sp_SearchArticles"
    cmd.CommandType = 4 ' adCmdStoredProc
    cmd.NamedParameters = True
    ' Add parameters
    cmd.Parameters.Append cmd.CreateParameter("@q", 200, 1, 400, q)
    cmd.Parameters.Append cmd.CreateParameter("@tags", 200, 1, 400, tags)
    If IsNumeric(authorId) And authorId > 0 Then
        cmd.Parameters.Append cmd.CreateParameter("@author_id", 3, 1, 0, CInt(authorId))
    Else
        cmd.Parameters.Append cmd.CreateParameter("@author_id", 3, 1, 0, Null)
    End If
    
    If IsDate(startDate) Then
        cmd.Parameters.Append cmd.CreateParameter("@start_date", 7, 1, 0, CDate(startDate))
    Else
        cmd.Parameters.Append cmd.CreateParameter("@start_date", 7, 1, 0, Null)
    End If
    
    If IsDate(endDate) Then
        cmd.Parameters.Append cmd.CreateParameter("@end_date", 7, 1, 0, CDate(endDate))
    Else
        cmd.Parameters.Append cmd.CreateParameter("@end_date", 7, 1, 0, Null)
    End If
    
    cmd.Parameters.Append cmd.CreateParameter("@page_size", 3, 1, 0, pageSize)
    cmd.Parameters.Append cmd.CreateParameter("@last_id", 20, 1, 0, CLng(lastId))
    cmd.Parameters.Append cmd.CreateParameter("@sort_by", 200, 1, 50, sortBy)
    cmd.Parameters.Append cmd.CreateParameter("@sort_dir", 200, 1, 4, sortDir)
    cmd.Parameters.Append cmd.CreateParameter("@debug", 11, 1, 0, debugSqlEnabled)
    
    Set rs = Nothing
    On Error Resume Next
    Set rs = cmd.Execute()
    If Err.Number <> 0 Or rs Is Nothing Then
        errorMsg = "Database query error: " & Err.Description
        result.Add "error", errorMsg
        Set SearchArticles = result
        On Error GoTo 0
        If Not conn Is Nothing Then CloseConnection conn
        Exit Function
    End If

    If debugSqlEnabled Then
        Set rs = AdvancePastDebugResultSet(rs)
    End If

    ' Process results
    count = 0
    Do While Not rs.EOF
        Dim article
        Set article = Server.CreateObject("Scripting.Dictionary")
        
        article.Add "article_id", rs("article_id").Value
        article.Add "title", rs("title").Value
        article.Add "snippet", rs("snippet").Value
        article.Add "tags", rs("tags").Value
        article.Add "author_id", rs("author_id").Value
        article.Add "published_at", rs("published_at").Value
        articles.Add count, article
        count = count + 1
        rs.MoveNext
    Loop

    ' Try to get total count if available (second result set)
    Dim totalCount
    totalCount = ReadTotalCountResultSet(rs)

    On Error GoTo 0

    dd articles(0)("article_id"), totalCount

    rs.Close
    Set rs = Nothing
    Set cmd = Nothing
    CloseConnection conn
    result.Add "articles", articles
    result.Add "count", count
    result.Add "total_count", totalCount
    result.Add "last_id", IIf(count > 0, articles(count-1)("article_id"), lastId)
    result.Add "has_more", (count = pageSize)
    Set SearchArticles = result
End Function

Function AdvancePastDebugResultSet(rs)
    If Not rs Is Nothing Then
        If Not rs.EOF Then
            WriteLog "lab5", "SEARCH DEBUG SQL: " & rs("search_sql").Value
            WriteLog "lab5", "SEARCH DEBUG COUNT SQL: " & rs("count_sql").Value
            WriteLog "lab5", "SEARCH DEBUG SCRIPT: " & rs("debug_script").Value
            WriteLog "lab5", "SEARCH DEBUG PARAMS: q=" & SafeOutput(rs("param_q").Value) & _
                "; tags=" & SafeOutput(rs("param_tags").Value) & _
                "; author_id=" & SafeOutput(rs("param_author_id").Value) & _
                "; start_date=" & SafeOutput(rs("param_start_date").Value) & _
                "; end_date=" & SafeOutput(rs("param_end_date").Value) & _
                "; page_size=" & SafeOutput(rs("param_page_size").Value) & _
                "; last_id=" & SafeOutput(rs("param_last_id").Value) & _
                "; sort_by=" & SafeOutput(rs("param_sort_by").Value) & _
                "; sort_dir=" & SafeOutput(rs("param_sort_dir").Value)
        End If
        Set AdvancePastDebugResultSet = rs.NextRecordset()
    Else
        Set AdvancePastDebugResultSet = Nothing
    End If
End Function

Function ReadTotalCountResultSet(rs)
    ReadTotalCountResultSet = 0
    If Not rs Is Nothing Then
        Set rs = rs.NextRecordset()
        If Not rs Is Nothing And Not rs.EOF Then
            dd rs("total_count").Value, "55455"
            ReadTotalCountResultSet = rs("total_count").Value
        End If
    End If
End Function

' Helper function to check if value is in array
Function IsInArray(value, arr)
    Dim i
    IsInArray = False
    For i = 0 To UBound(arr)
        If LCase(arr(i)) = LCase(value) Then
            IsInArray = True
            Exit Function
        End If
    Next
End Function

' Function to highlight search terms
Function HighlightText(text, searchTerm)
    Dim result, re, pattern
    result = Server.HTMLEncode(text)
    If searchTerm <> "" And Not IsNull(searchTerm) Then
        pattern = "(" & Replace(Server.HTMLEncode(searchTerm), "'", "''") & ")"
        Set re = New RegExp
        re.Pattern = pattern
        re.IgnoreCase = True
        re.Global = True
        result = re.Replace(result, "<mark>$1</mark>")
    End If
    HighlightText = result
End Function
%>
