<!--#include file="includes/common.inc"-->
<!--#include file="includes/db.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/security.inc"-->
<!--#include file="includes/FreeASPUpload.asp"-->

<%
If Not IsAuthenticated() Then
    Response.Redirect "login.asp?error=notloggedin"
End If

Dim fso, uploadFolder, uploaderForm, fileItem, filePath
Dim conn, cmd, sql, batchValues, batchCount
Dim processed, success, failed
Dim startTime, endTime, hasFile

processed = 0
success = 0
failed = 0
hasFile = False
batchCount = 0
batchValues = ""

uploadFolder = Server.MapPath("uploads/")
Set fso = Server.CreateObject("Scripting.FileSystemObject")
If Not fso.FolderExists(uploadFolder) Then
    fso.CreateFolder(uploadFolder)
End If

startTime = Timer()

If Request.TotalBytes > 0 Then
    Set uploaderForm = New FreeASPUpload
    uploaderForm.Upload()

    ' Validate CSRF token after upload
    Dim csrfToken
    csrfToken = Trim(uploaderForm.Form("csrf_token"))
    If csrfToken = "" Or CleanToken(csrfToken) <> CleanToken(Session("csrf_token")) Then
        Response.Redirect "upload_products.asp?error=csrf"
    End If

    ' Tìm file CSV
    If uploaderForm.UploadedFiles.Count > 0 Then
        Dim fileKey
        For Each fileKey In uploaderForm.UploadedFiles.Keys
            If LCase(fileKey) = "csvfile" Then
                Set fileItem = uploaderForm.UploadedFiles.Item(fileKey)
                hasFile = True
                Exit For
            End If
        Next
    End If

    If hasFile Then
        Dim fileName
        fileName = fileItem.FileName
        filePath = uploadFolder & "\products_import_" & GenerateSessionToken() & ".csv"
        
        ' Lưu file
        fileItem.SaveAs filePath
        
        If fso.FileExists(filePath) Then
            Dim csvFile, content, lines, headers, lineData
            Set csvFile = fso.OpenTextFile(filePath, 1)
            content = csvFile.ReadAll
            csvFile.Close
            
            lines = Split(content, vbCrLf)
            
            If UBound(lines) >= 0 Then
                headers = Split(LCase(lines(0)), ",")
                
                If headers(0) = "product_id" And headers(1) = "name" Then
                    Set conn = GetConnection()
                    
                    Dim i
                    For i = 1 To UBound(lines)
                        If Trim(lines(i)) <> "" Then
                            lineData = Split(lines(i), ",")
                            If UBound(lineData) >= 1 Then
                                Dim productId, productName, categoryId, price
                                productId = Trim(lineData(0))
                                productName = Trim(lineData(1))
                                categoryId = Trim(lineData(2))
                                price = Trim(lineData(3))

                                
                                If IsNumeric(productId) And productName <> "" Then
                                    productName = Replace(productName, "'", "''")
                                    
                                    If batchValues <> "" Then batchValues = batchValues & ","
                                    batchValues = batchValues & "(" & productId & ",'" & productName & "'," & categoryId & "," & price & ", GETDATE(), GETDATE())"
                                    batchCount = batchCount + 1
                                    processed = processed + 1
                                    
                                    If batchCount >= 1000 Then
                                        sql = "MERGE INTO test.dbo.products AS target " & _
                                              "USING (VALUES " & batchValues & ") AS source (product_id, name, category_id, price, created_at, updated_at) " & _
                                              "ON target.product_id = source.product_id " & _
                                              "WHEN MATCHED THEN UPDATE SET name = source.name, category_id = source.category_id, price = source.price, updated_at = source.updated_at " & _
                                              "WHEN NOT MATCHED THEN INSERT (product_id, name, category_id, price, created_at, updated_at) " & _
                                              "VALUES (source.product_id, source.name, source.category_id, source.price, source.created_at, source.updated_at);"

                                        conn.Execute sql
                                        success = success + batchCount
                                        batchValues = ""
                                        batchCount = 0
                                    End If
                                Else
                                    failed = failed + 1
                                End If
                            End If
                        End If
                    Next
                    
                    If batchValues <> "" Then
                        sql = "MERGE INTO test.dbo.products AS target " & _
                              "USING (VALUES " & batchValues & ") AS source (product_id, name, category_id, price, created_at, updated_at) " & _
                              "ON target.product_id = source.product_id " & _
                              "WHEN MATCHED THEN UPDATE SET name = source.name, category_id = source.category_id, price = source.price, updated_at = source.updated_at " & _
                              "WHEN NOT MATCHED THEN INSERT (product_id, name, category_id, price, created_at, updated_at) " & _
                              "VALUES (source.product_id, source.name, source.category_id, source.price, source.created_at, source.updated_at);"
                        conn.Execute sql
                        success = success + batchCount
                    End If
                    
                    CloseConnection conn
                Else
                    failed = UBound(lines)
                End If
            End If
            
            fso.DeleteFile filePath
        End If
    End If
End If

endTime = Timer()

WriteLog "lab4", "Products import: " & success & "/" & processed & " success, " & failed & " failed"
%>
<!DOCTYPE html>
<html>
<head>
    <title>Import Results</title>
    <style>
        body { font-family: Arial; padding: 20px; }
        .success { background: #e8f5e9; padding: 15px; border-left: 4px solid #4caf50; margin: 20px 0; }
        .error { background: #ffebee; padding: 15px; border-left: 4px solid #f44336; margin: 20px 0; }
        .btn { background: #667eea; color: white; padding: 10px 20px; text-decoration: none; display: inline-block; border-radius: 5px; }
    </style>
</head>
<body>
    <h1>Products Import Results</h1>
    <div class="success">
        Import completed!<br>
        Processed: <%= processed %> rows<br>
        Success: <%= success %> rows<br>
        Failed: <%= failed %> rows<br>
        Time: <%= FormatNumber(endTime - startTime, 2) %> seconds
    </div>
    <a href="upload_products.asp" class="btn">Upload More</a>
    <a href="sales_report.asp" class="btn">View Report</a>
</body>
</html>