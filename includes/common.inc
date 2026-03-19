<%

Option Explicit

Sub WriteLog(lab_name, message)
    ' Tạo file log
    Dim logPath, fso, logFile, timestamp
    
    logPath = Server.MapPath("logs/")
    
    ' Tạo thư mục logs nếu chưa tồn tại
    Set fso = Server.CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(logPath) Then
        fso.CreateFolder(logPath)
    End If
    
    timestamp = Now()
    Set logFile = fso.OpenTextFile(logPath & "\import_logs.txt", 8, True)
    logFile.WriteLine(timestamp & " - " & lab_name & " - " & message)
    logFile.Close
    
    Set fso = Nothing
    Set logFile = Nothing
End Sub

' Hàm kiểm tra file extension
Function IsValidCSV(filename)
    Dim ext
    ext = LCase(Mid(filename, InStrRev(filename, ".") + 1))
    IsValidCSV = (ext = "csv")
End Function

' Hàm làm sạch filename
Function SanitizeFilename(filename)
    Dim invalidChars
    invalidChars = "\/:*?""<>|"
    Dim i, cleanName
    
    cleanName = filename
    For i = 1 To Len(invalidChars)
        cleanName = Replace(cleanName, Mid(invalidChars, i, 1), "_")
    Next
    
    SanitizeFilename = cleanName
End Function

' Hàm format dữ liệu an toàn để hiển thị
Function SafeOutput(data)
    If IsNull(data) Or IsEmpty(data) Then
        SafeOutput = ""
    Else
        SafeOutput = Server.HTMLEncode(CStr(data))
    End If
End Function

' Biến toàn cục
Dim SITE_NAME
SITE_NAME = "ASP Classic Training - Lab 1"
%>