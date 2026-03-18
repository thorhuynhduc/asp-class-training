<!--#include file="includes/common.inc"-->
<!--#include file="includes/db.inc"-->
<!--#include file="includes/FreeASPUpload.asp"-->
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title><%= SafeOutput(SITE_NAME) %> - Import Users</title>
    <style>
        body {
            font-family: Arial, sans-serif;
            max-width: 1000px;
            margin: 50px auto;
            padding: 20px;
            background-color: #f5f5f5;
        }
        .container {
            background-color: white;
            border-radius: 8px;
            padding: 30px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
        }
        h1 {
            color: #333;
            border-bottom: 2px solid #e0e0e0;
            padding-bottom: 10px;
        }
        .summary {
            background-color: #e8f5e9;
            border-left: 4px solid #4CAF50;
            padding: 15px;
            margin: 20px 0;
            border-radius: 4px;
        }
        .error-box {
            background-color: #ffebee;
            border-left: 4px solid #f44336;
            padding: 15px;
            margin: 20px 0;
            border-radius: 4px;
            color: #c62828;
        }
        table {
            width: 100%;
            border-collapse: collapse;
            margin: 20px 0;
            background-color: white;
            box-shadow: 0 1px 3px rgba(0,0,0,0.1);
        }
        th {
            background-color: #4CAF50;
            color: white;
            padding: 12px;
            text-align: left;
        }
        td {
            padding: 10px;
            border-bottom: 1px solid #ddd;
        }
        tr:hover {
            background-color: #f5f5f5;
        }
        .status-active {
            color: #4CAF50;
            font-weight: bold;
        }
        .status-inactive {
            color: #f44336;
            font-weight: bold;
        }
        .progress-info {
            margin-top: 10px;
            padding: 10px;
            background-color: #e3f2fd;
            border-radius: 4px;
        }
        .btn-back {
            background-color: #2196F3;
            color: white;
            padding: 10px 20px;
            text-decoration: none;
            border-radius: 4px;
            display: inline-block;
            margin-top: 20px;
        }
        .btn-back:hover {
            background-color: #1976D2;
        }
    </style>
</head>
<body>
    <div class="container">
        <h1>Import Users from CSV</h1>
        
        <%
        Dim uploadFolder, fileExt, fileName, filePath
        Dim fso, uploadedFile, uploader, fileItem, fileContent, lines
        Dim header, headers, lineData
        Dim i, j, lineCount
        Dim isValid, errorMsg
        Dim startTime, endTime, processTime
        
        startTime = Timer()
        
        ' Tạo thư mục uploads nếu chưa tồn tại
        uploadFolder = Server.MapPath("uploads/")
        Set fso = Server.CreateObject("Scripting.FileSystemObject")
        
        If Not fso.FolderExists(uploadFolder) Then
            fso.CreateFolder(uploadFolder)
        End If
        
        ' Kiểm tra có file upload không
        If Request.TotalBytes > 0 Then
            ' SỬ DỤNG FREEASPUPLOAD
            Set uploader = New FreeASPUpload
            uploader.Upload()
            
            ' Lấy file đã upload
            Set fileItem = uploader.Files.Item("csvFile")
            
            If fileItem Is Nothing Or fileItem.FileName = "" Then
                errorMsg = "Vui lòng chọn file CSV để upload."
            Else
                fileName = fileItem.FileName
                fileExt = LCase(Mid(fileName, InStrRev(fileName, ".") + 1))
                
                ' Validate file extension
                If Not IsValidCSV(fileName) Then
                    errorMsg = "File không hợp lệ. Chỉ chấp nhận file .csv"
                    WriteLog "lab1", "Invalid file upload attempt: " & fileName
                    InsertLog "lab1", "Invalid file upload: " & fileName, "ERROR"
                Else
                    ' Sanitize filename và lưu file
                    fileName = SanitizeFilename(fileName)
                    filePath = uploadFolder & "\" & fileName
                    
                    ' Lưu file tạm
                    fileItem.SaveAs filePath
                    
                    ' Đọc và parse CSV
                    If fso.FileExists(filePath) Then
                        Set uploadedFile = fso.OpenTextFile(filePath, 1, False) ' 1 = ForReading
                        fileContent = uploadedFile.ReadAll
                        uploadedFile.Close
                        
                        ' Parse CSV line by line
                        lines = Split(fileContent, vbCrLf)
                        lineCount = UBound(lines) - LBound(lines) + 1
                        
                        ' Lấy header
                        If lineCount > 0 Then
                            header = lines(0)
                            headers = Split(header, ",")
                            
                            ' Ghi log
                            WriteLog "lab1", "Processing CSV file: " & fileName & " with " & lineCount & " lines"
                            InsertLog "lab1", "Started processing CSV: " & fileName, "SUCCESS"
                        %>
                        
                        <div class="summary">
                            <h3>✅ Import Summary</h3>
                            <p><strong>File:</strong> <%= SafeOutput(fileName) %></p>
                            <p><strong>Total lines:</strong> <%= lineCount %></p>
                            <p><strong>Data rows:</strong> <%= lineCount - 1 %></p>
                        </div>
                        
                        <h3>📊 Imported Data</h3>
                        <table>
                            <thead>
                                <tr>
                                    <% For i = 0 To UBound(headers) %>
                                        <th><%= SafeOutput(Trim(headers(i))) %></th>
                                    <% Next %>
                                </tr>
                            </thead>
                            <tbody>
                                <% 
                                ' Parse từng dòng dữ liệu (bỏ qua header)
                                For i = 1 To UBound(lines)
                                    If Trim(lines(i)) <> "" Then
                                        lineData = Split(lines(i), ",")
                                %>
                                <tr>
                                    <% For j = 0 To UBound(lineData) %>
                                        <td>
                                            <% 
                                            ' Format special fields
                                            If j = 3 Then ' status field
                                                Dim status
                                                status = Trim(lineData(j))
                                                If LCase(status) = "active" Then
                                                    Response.Write "<span class='status-active'>" & SafeOutput(status) & "</span>"
                                                ElseIf LCase(status) = "inactive" Then
                                                    Response.Write "<span class='status-inactive'>" & SafeOutput(status) & "</span>"
                                                Else
                                                    Response.Write SafeOutput(status)
                                                End If
                                            Else
                                                Response.Write SafeOutput(lineData(j))
                                            End If
                                            %>
                                        </td>
                                    <% Next %>
                                </tr>
                                <%
                                    End If
                                Next
                                %>
                            </tbody>
                        </table>
                        
                        <%
                            InsertLog "lab1", "Completed processing CSV: " & fileName & " (" & lineCount & " lines)", "SUCCESS"
                        Else
                            errorMsg = "File CSV không có dữ liệu hoặc định dạng không đúng."
                        End If
                        
                        fso.DeleteFile filePath
                        Set uploadedFile = Nothing
                    Else
                        errorMsg = "Không thể lưu file tạm."
                    End If
                End If
            End If
            Set fileItem = Nothing
        Else
            errorMsg = "Không có file nào được upload."
        End If
        
        If errorMsg <> "" Then
        %>
            <div class="error-box">
                <h3>❌ Error</h3>
                <p><%= SafeOutput(errorMsg) %></p>
            </div>
        <%
        End If
        
        Set fso = Nothing
        %>
        
        <a href="upload_users_demo.asp" class="btn-back">← Quay lại Upload</a>
        <a href="Default.asp" class="btn-back" style="background-color: #757575;">← Về Trang chủ</a>
    </div>
</body>
</html>