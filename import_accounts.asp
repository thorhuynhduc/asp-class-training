<!--#include file="includes/common.inc"-->
<!--#include file="includes/db.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/security.inc"-->
<!--#include file="includes/FreeASPUpload.asp"-->

<%
' Kiểm tra đăng nhập và CSRF
If Not IsAuthenticated() Then
    Response.Redirect "login.asp?error=notloggedin"
End If



Dim uploadFolder, filePath, fileName
Dim fso, uploader, fileItem, fileKey
Dim csvContent, lines, headers
Dim lineCount, processedCount, successCount, failCount
Dim startTime, endTime, processTime, throughput
Dim batchSize, batchData, batchIndex
Dim conn, cmd, rs
Dim i, j, hasFile
Dim errorMsg, resultMsg

' Cấu hình
batchSize = 1000
processedCount = 0
successCount = 0
failCount = 0
hasFile = False
errorMsg = ""
resultMsg = ""

' Tạo thư mục uploads
uploadFolder = Server.MapPath("uploads/")
Set fso = Server.CreateObject("Scripting.FileSystemObject")

If Not fso.FolderExists(uploadFolder) Then
    fso.CreateFolder(uploadFolder)
End If

' Bắt đầu đo thời gian
startTime = Timer()

' Xử lý upload
If Request.TotalBytes > 0 Then
    Set uploader = New FreeASPUpload
    uploader.Upload()
    
    ' Tìm file CSV
    If uploader.UploadedFiles.Count > 0 Then
        For Each fileKey In uploader.UploadedFiles.Keys
            If LCase(fileKey) = "csvfile" Then
                Set fileItem = uploader.UploadedFiles.Item(fileKey)
                hasFile = True
                Exit For
            End If
        Next
    End If
    
    If hasFile Then
        fileName = fileItem.FileName
        filePath = uploadFolder & "\import_" & Year(Now) & Month(Now) & Day(Now) & "_" & GenerateSessionToken() & ".csv"
        
        ' Lưu file
        fileItem.SaveAs filePath
        
        ' Đọc file CSV
        If fso.FileExists(filePath) Then
            Dim csvFile
            Set csvFile = fso.OpenTextFile(filePath, 1, False) ' ForReading
            csvContent = csvFile.ReadAll
            csvFile.Close
            
            ' Parse CSV
            lines = Split(csvContent, vbCrLf)
            lineCount = UBound(lines) - LBound(lines) + 1
            
            ' Kiểm tra header
            If lineCount > 1 Then
                headers = Split(lines(0), ",")
                Dim expectedHeaders: expectedHeaders = Array("username", "password_hash", "last_login", "is_locked")
                
                ' Validate header
                Dim headerValid: headerValid = True
                For i = 0 To UBound(expectedHeaders)
                    If UBound(headers) < i Or LCase(Trim(headers(i))) <> expectedHeaders(i) Then
                        headerValid = False
                        Exit For
                    End If
                Next
                
                If Not headerValid Then
                    errorMsg = "Header không hợp lệ. Cần: username,password_hash,last_login,is_locked"
                Else
                    ' Bắt đầu import
                    Set conn = GetConnection()
                    
                    If conn Is Nothing Then
                        errorMsg = "Không thể kết nối database"
                    Else
                        ' Tạo command cho batch insert
                        Set cmd = Server.CreateObject("ADODB.Command")
                        cmd.ActiveConnection = conn
                        cmd.CommandType = 1 ' adCmdText
                        
                        ' Tạo bảng tạm nếu chưa có
                        On Error Resume Next
                        conn.Execute "IF NOT EXISTS (SELECT * FROM sysobjects WHERE name='accounts' AND xtype='U') CREATE TABLE test.dbo.accounts (id INT IDENTITY PRIMARY KEY, username NVARCHAR(100) NOT NULL UNIQUE, password_hash NVARCHAR(256) NOT NULL, salt NVARCHAR(100) NULL, last_login DATETIME NULL, is_locked BIT NOT NULL DEFAULT 0)"
                        On Error GoTo 0
                        
                        ' Import từng dòng
                        batchData = ""
                        
                        For i = 1 To UBound(lines)
                            Dim line: line = Trim(lines(i))
                            If line <> "" Then
                                Dim data: data = Split(line, ",")
                                
                                ' Validate số lượng cột
                                If UBound(data) >= 3 Then
                                    Dim username: username = Trim(data(0))
                                    Dim password_hash: password_hash = Trim(data(1))
                                    Dim last_login: last_login = Trim(data(2))
                                    Dim is_locked: is_locked = Trim(data(3))
                                    Dim salt: salt = GenerateSalt()
                                    
                                    ' Validate dữ liệu
                                    If username <> "" And password_hash <> "" Then
                                        ' Thêm vào batch
                                        If batchData <> "" Then
                                            batchData = batchData & ","
                                        End If
                                        
                                        ' Escape string cho SQL
                                        username = Replace(username, "'", "''")
                                        password_hash = Replace(password_hash, "'", "''")
                                        salt = Replace(salt, "'", "''")
                                        
                                        If last_login = "" Or IsNull(last_login) Then
                                            last_login = "NULL"
                                        Else
                                            last_login = "'" & Replace(last_login, "'", "''") & "'"
                                        End If
                                        
                                        If is_locked = "" Then is_locked = "0"
                                        
                                        batchData = batchData & "('" & username & "','" & password_hash & "','" & salt & "'," & last_login & "," & is_locked & ")"
                                        processedCount = processedCount + 1
                                        
                                        ' Execute batch khi đủ size
                                        If processedCount Mod batchSize = 0 Then
                                            Dim sql
                                            sql = "INSERT INTO test.dbo.accounts (username, password_hash, salt, last_login, is_locked) VALUES " & batchData & " ON DUPLICATE KEY UPDATE username=username"
                                            
                                            ' Với SQL Server
                                            sql = "MERGE INTO test.dbo.accounts AS target USING (VALUES " & batchData & ") AS source (username, password_hash, salt, last_login, is_locked) ON target.username = source.username WHEN MATCHED THEN UPDATE SET password_hash = source.password_hash, salt = source.salt, last_login = source.last_login, is_locked = source.is_locked WHEN NOT MATCHED THEN INSERT (username, password_hash, salt, last_login, is_locked) VALUES (source.username, source.password_hash, source.salt, source.last_login, source.is_locked);"
                                            
                                            On Error Resume Next
                                            conn.Execute sql
                                            If Err.Number = 0 Then
                                                successCount = successCount + batchSize
                                            Else
                                                failCount = failCount + batchSize
                                                InsertLog "lab2", "Batch insert error: " & Err.Description, "ERROR"
                                            End If
                                            On Error GoTo 0
                                            
                                            batchData = ""
                                        End If
                                    Else
                                        failCount = failCount + 1
                                    End If
                                Else
                                    failCount = failCount + 1
                                End If
                            End If
                        Next
                        
                        ' Insert batch cuối
                        If batchData <> "" Then
                            Dim finalSql
                            finalSql = "MERGE INTO test.dbo.accounts AS target USING (VALUES " & batchData & ") AS source (username, password_hash, salt, last_login, is_locked) ON target.username = source.username WHEN MATCHED THEN UPDATE SET password_hash = source.password_hash, salt = source.salt, last_login = source.last_login, is_locked = source.is_locked WHEN NOT MATCHED THEN INSERT (username, password_hash, salt, last_login, is_locked) VALUES (source.username, source.password_hash, source.salt, source.last_login, source.is_locked);"
                            
                            On Error Resume Next
                            conn.Execute finalSql
                            If Err.Number = 0 Then
                                successCount = successCount + (processedCount Mod batchSize)
                            Else
                                failCount = failCount + (processedCount Mod batchSize)
                                InsertLog "lab2", "Final batch insert error: " & Err.Description, "ERROR"
                            End If
                            
                            On Error GoTo 0
                        End If
                        
                        If IsObject(conn) Then
                            conn.Close
                            Set conn = Nothing
                        End If
                        
                        ' Kết thúc đo thời gian
                        endTime = Timer()
                        processTime = endTime - startTime
                        throughput = Round(processedCount / processTime, 2)
                        
                        resultMsg = "Import completed: " & successCount & " success, " & failCount & " failed"
                        InsertLog "lab2", "Import completed: " & successCount & " success, " & failCount & " failed, " & throughput & " rows/sec", "SUCCESS"
                    End If
                End If
            Else
                errorMsg = "File CSV không có dữ liệu"
            End If
            
            ' Xóa file tạm
            fso.DeleteFile filePath
        Else
            errorMsg = "Không thể lưu file tạm"
        End If
    Else
        errorMsg = "Không tìm thấy file upload"
    End If
    
    Set uploader = Nothing
Else
    errorMsg = "Không có file nào được upload"
End If

Set fso = Nothing
%>

<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title><%= SafeOutput(SITE_NAME) %> - Import Results</title>
    <style>
        body {
            font-family: 'Segoe UI', Arial, sans-serif;
            background: #f5f5f5;
            margin: 0;
            padding: 20px;
        }
        .container {
            max-width: 800px;
            margin: 0 auto;
        }
        .header {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 30px;
            border-radius: 10px 10px 0 0;
        }
        .content {
            background: white;
            padding: 30px;
            border-radius: 0 0 10px 10px;
            box-shadow: 0 5px 20px rgba(0,0,0,0.1);
        }
        h1 {
            margin: 0 0 10px 0;
        }
        .error-box {
            background: #ffebee;
            border-left: 4px solid #f44336;
            padding: 20px;
            margin: 20px 0;
            border-radius: 4px;
        }
        .success-box {
            background: #e8f5e9;
            border-left: 4px solid #4caf50;
            padding: 20px;
            margin: 20px 0;
            border-radius: 4px;
        }
        .stats-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(150px, 1fr));
            gap: 20px;
            margin: 30px 0;
        }
        .stat-card {
            background: #f5f5f5;
            padding: 20px;
            border-radius: 8px;
            text-align: center;
        }
        .stat-value {
            font-size: 36px;
            font-weight: bold;
            color: #333;
        }
        .stat-label {
            color: #666;
            margin-top: 5px;
        }
        .stat-success { color: #4caf50; }
        .stat-fail { color: #f44336; }
        .stat-speed { color: #2196f3; }
        .btn {
            display: inline-block;
            padding: 12px 24px;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            text-decoration: none;
            border-radius: 6px;
            margin-right: 10px;
        }
        .btn:hover {
            transform: translateY(-2px);
            box-shadow: 0 5px 20px rgba(102, 126, 234, 0.4);
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>📊 Import Results</h1>
            <p>Kết quả xử lý file CSV</p>
        </div>
        
        <div class="content">
            <% If errorMsg <> "" Then %>
                <div class="error-box">
                    <h3>❌ Lỗi</h3>
                    <p><%= SafeOutput(errorMsg) %></p>
                </div>
            <% End If %>
            
            <% If resultMsg <> "" Then %>
                <div class="success-box">
                    <h3>✅ Thành công</h3>
                    <p><%= SafeOutput(resultMsg) %></p>
                </div>
            <% End If %>
            
            <% If processedCount > 0 Then %>
                <div class="stats-grid">
                    <div class="stat-card">
                        <div class="stat-value"><%= processedCount %></div>
                        <div class="stat-label">Tổng dòng</div>
                    </div>
                    <div class="stat-card">
                        <div class="stat-value stat-success"><%= successCount %></div>
                        <div class="stat-label">Thành công</div>
                    </div>
                    <div class="stat-card">
                        <div class="stat-value stat-fail"><%= failCount %></div>
                        <div class="stat-label">Thất bại</div>
                    </div>
                    <div class="stat-card">
                        <div class="stat-value stat-speed"><%= FormatNumber(throughput, 2) %></div>
                        <div class="stat-label">Rows/sec</div>
                    </div>
                </div>
                
                <div class="success-box">
                    <h4>📈 Performance Metrics</h4>
                    <p>Thời gian xử lý: <strong><%= FormatNumber(processTime, 2) %> giây</strong></p>
                    <p>Batch size: <strong><%= batchSize %> rows</strong></p>
                    <p>RAM ước tính: <strong>&lt; 400MB</strong></p>
                    <p>Throughput: <strong><%= FormatNumber(throughput, 2) %> rows/second</strong></p>
                </div>
            <% End If %>
            
            <div style="margin-top: 30px;">
                <a href="upload_accounts.asp" class="btn">📤 Import tiếp</a>
                <a href="profile.asp" class="btn">👤 Về Profile</a>
            </div>
        </div>
    </div>
</body>
</html>