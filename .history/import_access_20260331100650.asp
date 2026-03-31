<!--#include file="includes/common.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/error_handler.inc"-->
<!--#include file="includes/access_db.inc"-->

<%
If Not IsAuthenticated() Then
    Response.Redirect "login.asp?error=notloggedin"
End If

Dim conn, cmd, fso, csvFile, filePath, line, lineNum, headers
Dim processed, success, failed, startTime, endTime, fileName
Dim productId, name, category, price

processed = 0
success = 0
failed = 0
startTime = Timer()

' Check for uploaded file
If Request.TotalBytes > 0 Then
    Dim uploadFolder, uploader, fileItem
    uploadFolder = Server.MapPath("uploads/")
    Set fso = Server.CreateObject("Scripting.FileSystemObject")
    
    If Not fso.FolderExists(uploadFolder) Then
        fso.CreateFolder(uploadFolder)
    End If
    
    ' Simple upload handling (without FreeASPUpload for demo)
    ' In production, use proper upload handler
    
    ' For demo, assume file is uploaded and saved
    fileName = "products_utf8.csv"
    filePath = uploadFolder & "\" & fileName
    
    If fso.FileExists(filePath) Then
        ' Open file with UTF-8 encoding
        Set csvFile = fso.OpenTextFile(filePath, 1, False, -1) ' -1 = TristateTrue for Unicode
        
        ' Process line by line (streaming)
        lineNum = 0
        Do While Not csvFile.AtEndOfStream
            line = Trim(csvFile.ReadLine)
            If line <> "" Then
                lineNum = lineNum + 1
                
                If lineNum = 1 Then
                    ' Skip header
                    headers = Split(line, ",")
                Else
                    ' Parse data
                    Dim data: data = Split(line, ",")
                    If UBound(data) >= 3 Then
                        productId = Trim(data(0))
                        name = Trim(data(1))
                        category = Trim(data(2))
                        price = Trim(data(3))
                        
                        If name <> "" And IsNumeric(price) Then
                            ' Insert into Access
                            Call AccessCreateProduct(name, category, CDbl(price))
                            success = success + 1
                        Else
                            failed = failed + 1
                        End If
                        processed = processed + 1
                    Else
                        failed = failed + 1
                    End If
                End If
            End If
        Loop
        
        csvFile.Close
        fso.DeleteFile filePath
    End If
Else
    ' No file uploaded, show form
    Response.Redirect "upload_access.asp"
End If

endTime = Timer()

Call LogOperation("lab6", fileName, processed, failed, CInt(endTime - startTime))
%>
<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8">
    <title>Import Results</title>
    <style>
        body { font-family: Arial; padding: 20px; background: #f5f5f5; }
        .container { max-width: 600px; margin: 0 auto; }
        .header { background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); color: white; padding: 20px; border-radius: 10px 10px 0 0; }
        .content { background: white; padding: 30px; border-radius: 0 0 10px 10px; box-shadow: 0 2px 10px rgba(0,0,0,0.1); }
        .stats { display: flex; gap: 20px; justify-content: center; margin: 20px 0; }
        .stat { text-align: center; }
        .stat-value { font-size: 28px; font-weight: bold; }
        .btn { background: #667eea; color: white; padding: 10px 20px; text-decoration: none; display: inline-block; border-radius: 5px; }
        .success { background: #e8f5e9; border-left: 4px solid #4caf50; padding: 15px; margin: 20px 0; }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>📊 Import Results</h1>
        </div>
        <div class="content">
            <div class="stats">
                <div class="stat">
                    <div class="stat-value"><%= processed %></div>
                    <div>Processed</div>
                </div>
                <div class="stat">
                    <div class="stat-value" style="color: #4caf50;"><%= success %></div>
                    <div>Success</div>
                </div>
                <div class="stat">
                    <div class="stat-value" style="color: #f44336;"><%= failed %></div>
                    <div>Failed</div>
                </div>
                <div class="stat">
                    <div class="stat-value"><%= FormatNumber(endTime - startTime, 2) %>s</div>
                    <div>Time</div>
                </div>
            </div>
            <div class="success">
                <strong>✅ Import completed!</strong><br>
                File: <%= fileName %><br>
                Throughput: <%= FormatNumber(success / (endTime - startTime), 0) %> rows/second
            </div>
            <a href="products_list.asp" class="btn">View Products</a>
        </div>
    </div>
</body>
</html>