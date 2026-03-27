<!--#include file="includes/common.inc"-->
<!--#include file="includes/db.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/security.inc"-->
<!--#include file="includes/FreeASPUpload.asp"-->

<%
If Not IsAuthenticated() Then
    Response.Redirect "login.asp?error=notloggedin"
End If

Dim fso, uploadFolder, uploader, fileItem, filePath
Dim conn, cmd, batchValuesWithId, batchValuesWithoutId, batchCountWithId, batchCountWithoutId
Dim processed, success, failed, startTime, endTime
Dim fileName, errorMsg

' Configuration
batchCountWithId = 0
batchCountWithoutId = 0
batchValuesWithId = ""
batchValuesWithoutId = ""
processed = 0
success = 0
failed = 0
errorMsg = ""

' Create upload folder
uploadFolder = Server.MapPath("uploads/")
Set fso = Server.CreateObject("Scripting.FileSystemObject")
If Not fso.FolderExists(uploadFolder) Then
    fso.CreateFolder(uploadFolder)
End If

startTime = Timer()

' Process upload
If Request.TotalBytes > 0 Then
    Set uploader = New FreeASPUpload
    uploader.Upload()
    
    If uploader.UploadedFiles.Exists("csvFile") Then
        Set fileItem = uploader.UploadedFiles.Item("csvFile")
        fileName = fileItem.FileName
        filePath = uploadFolder & "\articles_import_" & GenerateSessionToken() & ".csv"

        fileItem.SaveAs filePath
        
        If fso.FileExists(filePath) Then
            ' STREAMING IMPORT - Read line by line
            Dim csvFile, line, lineNum, headers, lineData
            Dim articleId, title, body, tags, authorId, publishedAt
            
            Set csvFile = fso.OpenTextFile(filePath, 1, False) ' ForReading
            
            ' Read header
            If Not csvFile.AtEndOfStream Then
                line = csvFile.ReadLine
                headers = Split(LCase(line), ",")
                
                ' Validate headers
                If UBound(headers) < 5 Then
                    errorMsg = "Invalid CSV format. Expected headers: article_id,title,body,tags,author_id,published_at"
                End If
            End If
            
            If errorMsg = "" Then
                Set conn = GetConnection()
                
                If conn Is Nothing Then
                    errorMsg = "Database connection failed"
                Else
                    ' Process line by line (streaming)
                    lineNum = 1
                    Do While Not csvFile.AtEndOfStream
                        line = Trim(csvFile.ReadLine)
                        If line <> "" Then
                            lineData = Split(line, ",")
                            
                            If UBound(lineData) >= 5 Then
                                articleId = Trim(lineData(0))
                                title = Trim(lineData(1))
                                body = Trim(lineData(2))
                                tags = Trim(lineData(3))
                                authorId = Trim(lineData(4))
                                publishedAt = Trim(lineData(5))

                                ' Validate required fields & types
                                Dim validRow
                                validRow = True
                                If title = "" Or body = "" Or publishedAt = "" Then
                                    validRow = False
                                End If
                                If Not IsDate(publishedAt) Then
                                    validRow = False
                                    WriteLog "lab5", "Invalid date at line " & lineNum & ": " & publishedAt
                                End If
                                If authorId = "" Or Not IsNumeric(authorId) Then
                                    validRow = False
                                    WriteLog "lab5", "Invalid author_id at line " & lineNum & ": " & authorId
                                End If
                                If validRow Then
                                    ' Escape single quotes
                                    title = Replace(title, "'", "''")
                                    body = Replace(body, "'", "''")
                                    tags = Replace(tags, "'", "''")
                                    publishedAt = Replace(publishedAt, "'", "''")
                                    ' Build batch values
                                    If articleId <> "" And IsNumeric(articleId) Then
                                        If batchValuesWithId <> "" Then batchValuesWithId = batchValuesWithId & ","
                                        batchValuesWithId = batchValuesWithId & "(" & articleId & ",'" & title & "','" & body & "','" & tags & "'," & authorId & ",'" & publishedAt & "')"
                                        batchCountWithId = batchCountWithId + 1
                                    Else
                                        If batchValuesWithoutId <> "" Then batchValuesWithoutId = batchValuesWithoutId & ","
                                        batchValuesWithoutId = batchValuesWithoutId & "('" & title & "','" & body & "','" & tags & "'," & authorId & ",'" & publishedAt & "')"
                                        batchCountWithoutId = batchCountWithoutId + 1
                                    End If

                                    processed = processed + 1
                                    If batchCountWithId >= 1000 Then
                                        ExecuteBatchInsert batchValuesWithId, True, batchCountWithId
                                        batchValuesWithId = ""
                                        batchCountWithId = 0
                                    End If
                                    If batchCountWithoutId >= 1000 Then
                                        ExecuteBatchInsert batchValuesWithoutId, False, batchCountWithoutId
                                        batchValuesWithoutId = ""
                                        batchCountWithoutId = 0
                                    End If
                                Else
                                    failed = failed + 1
                                    WriteLog "lab5", "Invalid row at line " & lineNum & ": missing or invalid fields"
                                End If
                            Else
                                failed = failed + 1
                                WriteLog "lab5", "Invalid row at line " & lineNum & ": not enough columns"
                            End If
                        End If
                        lineNum = lineNum + 1
                    Loop
                    
                    ' Execute remaining batch
                    If batchValuesWithId <> "" Then
                        ExecuteBatchInsert batchValuesWithId, True, batchCountWithId
                    End If
                    If batchValuesWithoutId <> "" Then
                        ExecuteBatchInsert batchValuesWithoutId, False, batchCountWithoutId
                    End If
                    
                    CloseConnection conn
                End If
            End If
            
            csvFile.Close
            fso.DeleteFile filePath
        Else
            errorMsg = "Failed to save uploaded file"
        End If
    Else
        errorMsg = "No CSV file uploaded"
    End If
End If

endTime = Timer()

' Record import log
WriteLog "lab5", "Import completed: " & success & "/" & processed & " success, " & failed & " failed, File: " & fileName

Sub ExecuteBatchInsert(values, includeArticleId, rowsInBatch)
    Dim sql
    
    On Error Resume Next

    If includeArticleId Then
        sql = "SET IDENTITY_INSERT test.dbo.articles ON; " & _
              "MERGE INTO test.dbo.articles AS target " & _
              "USING (VALUES " & values & ") AS source (article_id, title, body, tags, author_id, published_at) " & _
              "ON target.article_id = source.article_id " & _
              "WHEN MATCHED THEN UPDATE SET " & _
              "    title = source.title, " & _
              "    body = source.body, " & _
              "    tags = source.tags, " & _
              "    author_id = source.author_id, " & _
              "    published_at = source.published_at " & _
              "WHEN NOT MATCHED THEN INSERT (article_id, title, body, tags, author_id, published_at) " & _
              "VALUES (source.article_id, source.title, source.body, source.tags, source.author_id, source.published_at); " & _
              "SET IDENTITY_INSERT test.dbo.articles OFF;"
    Else
        sql = "INSERT INTO test.dbo.articles (title, body, tags, author_id, published_at) " & _
              "SELECT source.title, source.body, source.tags, source.author_id, source.published_at " & _
              "FROM (VALUES " & values & ") AS source (title, body, tags, author_id, published_at);"
    End If
    
    conn.Execute sql
    
    If Err.Number = 0 Then
        success = success + rowsInBatch
    Else
        failed = failed + rowsInBatch
        WriteLog "lab5", "Batch insert error: " & Err.Description
    End If
    
    On Error GoTo 0
End Sub

Set fso = Nothing
%>
<!DOCTYPE html>
<html>
<head>
    <title>Import Results</title>
    <style>
        body { font-family: Arial; padding: 20px; background: #f5f5f5; }
        .container { max-width: 600px; margin: 0 auto; }
        .header { background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); color: white; padding: 20px; border-radius: 10px 10px 0 0; }
        .content { background: white; padding: 30px; border-radius: 0 0 10px 10px; box-shadow: 0 2px 10px rgba(0,0,0,0.1); }
        .success { background: #e8f5e9; border-left: 4px solid #4caf50; padding: 15px; margin: 20px 0; border-radius: 4px; }
        .error { background: #ffebee; border-left: 4px solid #f44336; padding: 15px; margin: 20px 0; border-radius: 4px; }
        .stats { display: flex; gap: 20px; justify-content: center; margin: 20px 0; }
        .stat { text-align: center; }
        .stat-value { font-size: 28px; font-weight: bold; }
        .stat-label { color: #666; }
        .btn { background: #667eea; color: white; padding: 10px 20px; text-decoration: none; display: inline-block; border-radius: 5px; margin-top: 20px; }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>Import Results</h1>
        </div>
        <div class="content">
            <% If errorMsg <> "" Then %>
                <div class="error">
                    <strong>Error:</strong> <%= Server.HTMLEncode(errorMsg) %>
                </div>
            <% Else %>
                <div class="stats">
                    <div class="stat">
                        <div class="stat-value"><%= processed %></div>
                        <div class="stat-label">Processed</div>
                    </div>
                    <div class="stat">
                        <div class="stat-value" style="color: #4caf50;"><%= success %></div>
                        <div class="stat-label">Success</div>
                    </div>
                    <div class="stat">
                        <div class="stat-value" style="color: #f44336;"><%= failed %></div>
                        <div class="stat-label">Failed</div>
                    </div>
                    <div class="stat">
                        <div class="stat-value"><%= FormatNumber(endTime - startTime, 2) %>s</div>
                        <div class="stat-label">Time</div>
                    </div>
                </div>
                <div class="success">
                    <strong>Import completed successfully!</strong><br>
                    Throughput: <%= FormatNumber(success / (endTime - startTime), 0) %> rows/second
                </div>
            <% End If %>
            <a href="search.asp" class="btn">Search Articles</a>
            <a href="upload_articles.asp" class="btn">Upload More</a>
        </div>
    </div>
</body>
</html>
