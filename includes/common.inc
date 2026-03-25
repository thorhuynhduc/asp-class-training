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

Function SafeNumber(value, defaultValue, decimalPlaces)
    On Error Resume Next
    
    ' Kiểm tra giá trị
    If IsNull(value) Or IsEmpty(value) Then
        SafeNumber = defaultValue
        Exit Function
    End If
    
    ' Kiểm tra có phải số không
    If Not IsNumeric(value) Then
        SafeNumber = defaultValue
        Exit Function
    End If
    
    ' Format theo số decimal places
    If decimalPlaces = 0 Then
        SafeNumber = FormatNumber(value, 0)
    Else
        SafeNumber = FormatNumber(value, decimalPlaces)
    End If
    
    If Err.Number <> 0 Then
        SafeNumber = defaultValue
    End If
    
    On Error GoTo 0
End Function

Function ConvertToSQLDate(inputDate)
    Dim arrDate, dayVal, monthVal, yearVal
    
    ' Giả sử input là "1/10/2026" (dd/MM/yyyy)
    arrDate = Split(inputDate, "/")
    
    If UBound(arrDate) = 2 Then
        monthVal = arrDate(0)
        dayVal = arrDate(1)
        yearVal = arrDate(2)
        
        ' Format YYYY-MM-DD (an toàn với SQL Server)
        ConvertToSQLDate = yearVal & "-" & Right("0" & monthVal, 2) & "-" & Right("0" & dayVal, 2)
    Else
        ConvertToSQLDate = inputDate
    End If
End Function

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

' Hàm dd - dump and die
Sub dd(variable, varName)
    Call DumpVariable(variable, varName)
    Response.End
End Sub

' ====================================================
' HÀM DEBUG ĐƠN GIẢN VÀ ỔN ĐỊNH
' ====================================================

' Hàm dump variable - phiên bản đơn giản, không dùng indent phức tạp
Sub DumpVariable(var, varName)
    If IsEmpty(varName) Or varName = "" Then
        varName = "Variable"
    End If
    
    Response.Write "<div style='background:#1e1e1e; color:#d4d4d4; font-family:Consolas,Monaco,monospace; padding:15px; margin:10px 0; border-radius:5px; border-left:5px solid #ff6b6b; overflow:auto;'>"
    Response.Write "<div style='color:#ff6b6b; font-weight:bold; margin-bottom:10px;'>[DEBUG] " & Server.HTMLEncode(varName) & "</div>"
    
    Call SimplePrint(var, 0)
    
    Response.Write "</div>"
End Sub

' Hàm in biến đơn giản - KHÔNG DÙNG String() function
Sub SimplePrint(var, level)
    Dim i, key, dataType, indentStr
    
    ' Tạo indent bằng cách lặp đơn giản
    indentStr = ""
    For i = 1 To level
        indentStr = indentStr & "&nbsp;&nbsp;"
    Next
    
    If IsNull(var) Then
        Response.Write indentStr & "<span style='color:#569cd6;'>NULL</span><br>"
        Exit Sub
    End If
    
    If IsEmpty(var) Then
        Response.Write indentStr & "<span style='color:#569cd6;'>Empty</span><br>"
        Exit Sub
    End If
    
    On Error Resume Next
    dataType = TypeName(var)
    If Err.Number <> 0 Then dataType = "Unknown"
    On Error GoTo 0
    
    Select Case dataType
        Case "Integer", "Long", "Byte", "Short", "Double", "Single", "Currency", "Decimal"
            Response.Write indentStr & "<span style='color:#b5cea8;'>" & var & "</span> "
            Response.Write "<span style='color:#6a9955;'>(" & dataType & ")</span><br>"
            
        Case "String"
            Dim dispStr
            dispStr = Server.HTMLEncode(var)
            Response.Write indentStr & "<span style='color:#ce9178;'>""" & dispStr & """</span> "
            Response.Write "<span style='color:#6a9955;'>(" & dataType & ", len=" & Len(var) & ")</span><br>"
            
        Case "Boolean"
            If var Then
                Response.Write indentStr & "<span style='color:#569cd6;'>True</span> "
            Else
                Response.Write indentStr & "<span style='color:#569cd6;'>False</span> "
            End If
            Response.Write "<span style='color:#6a9955;'>(" & dataType & ")</span><br>"
            
        Case "Date"
            Response.Write indentStr & "<span style='color:#b5cea8;'>" & var & "</span> "
            Response.Write "<span style='color:#6a9955;'>(" & dataType & ")</span><br>"
            
        Case "Object"
            If var Is Nothing Then
                Response.Write indentStr & "<span style='color:#569cd6;'>Nothing</span><br>"
            Else
                Response.Write indentStr & "<span style='color:#4ec9b0;'>Object: " & dataType & "</span><br>"
                
                On Error Resume Next
                If dataType = "Dictionary" Then
                    For Each key In var
                        Response.Write indentStr & "&nbsp;&nbsp;[<span style='color:#9cdcfe;'>" & Server.HTMLEncode(key) & "</span>] => "
                        Call SimplePrint(var(key), level + 1)
                    Next
                ElseIf InStr(dataType, "Recordset") > 0 Then
                    If Not var.EOF Then
                        For i = 0 To var.Fields.Count - 1
                            Response.Write indentStr & "&nbsp;&nbsp;<span style='color:#9cdcfe;'>" & var.Fields(i).Name & "</span> => "
                            Call SimplePrint(var.Fields(i).Value, level + 1)
                        Next
                    Else
                        Response.Write indentStr & "&nbsp;&nbsp;<span style='color:#6a9955;'>[empty recordset]</span><br>"
                    End If
                End If
                On Error GoTo 0
            End If
            
        Case Else
            If IsArray(var) Then
                Dim lb, ub, arrLen
                On Error Resume Next
                lb = LBound(var)
                ub = UBound(var)
                If Err.Number <> 0 Then
                    lb = 0
                    ub = 0
                End If
                On Error GoTo 0
                
                arrLen = ub - lb + 1
                Response.Write indentStr & "<span style='color:#4ec9b0;'>Array(" & arrLen & ")</span><br>"
                
                Dim maxDisplay: maxDisplay = 20
                For i = lb To ub
                    If i - lb >= maxDisplay Then
                        Response.Write indentStr & "&nbsp;&nbsp;<span style='color:#6a9955;'>... and " & (arrLen - maxDisplay) & " more</span><br>"
                        Exit For
                    End If
                    Response.Write indentStr & "&nbsp;&nbsp;[<span style='color:#b5cea8;'>" & i & "</span>] => "
                    Call SimplePrint(var(i), level + 1)
                Next
            Else
                Response.Write indentStr & "<span style='color:#ce9178;'>" & Server.HTMLEncode(CStr(var)) & "</span> "
                Response.Write "<span style='color:#6a9955;'>(" & dataType & ")</span><br>"
            End If
    End Select
End Sub

' Hàm debug để kiểm tra biến
Sub CheckVariable(varName, varValue)
    If Err.Number <> 0 Then
        Response.Write "<div style='color:red; background:#ffeeee; padding:5px; margin:2px;'>"
        Response.Write "ERROR at variable: <strong>" & varName & "</strong><br>"
        Response.Write "Error Number: " & Err.Number & "<br>"
        Response.Write "Error Description: " & Err.Description & "<br>"
        Response.Write "Line: " & varName & " is undefined or invalid<br>"
        Response.Write "</div>"
        Err.Clear
    End If
End Sub

Sub ClearCommandParameters(cmd)
    On Error Resume Next
    If Not cmd Is Nothing Then
        Do While cmd.Parameters.Count > 0
            cmd.Parameters.Delete 0
        Loop
    End If
    On Error GoTo 0
End Sub

' Hàm tạo timestamp an toàn cho tên file
Function GetSafeTimestamp()
    Dim currentDate, currentYear, currentMonth, currentDay
    Dim currentHour, currentMinute, currentSecond
    
    currentDate = Now()
    currentYear = Year(currentDate)
    currentMonth = Right("0" & Month(currentDate), 2)
    currentDay = Right("0" & Day(currentDate), 2)
    currentHour = Right("0" & Hour(currentDate), 2)
    currentMinute = Right("0" & Minute(currentDate), 2)
    currentSecond = Right("0" & Second(currentDate), 2)
    
    GetSafeTimestamp = currentYear & currentMonth & currentDay & "_" & _
                       currentHour & currentMinute & currentSecond
End Function


Function IIf(condition, truePart, falsePart)
    ' Debug: In ra thông tin khi có lỗi
    On Error Resume Next
    
    Dim debugMsg
    debugMsg = ""
    
    If Err.Number <> 0 Then
        debugMsg = "ERROR BEFORE IIf: " & Err.Description & "<br>"
        Err.Clear
    End If
    
    ' Kiểm tra tham số truePart có phải là recordset field không
    If IsObject(truePart) Then
        If TypeName(truePart) = "Recordset" Then
            debugMsg = debugMsg & "WARNING: truePart is a Recordset object<br>"
        End If
    End If
    
    If condition Then
        IIf = truePart
    Else
        IIf = falsePart
    End If
    
    If Err.Number <> 0 Then
        debugMsg = debugMsg & "ERROR in IIf: " & Err.Description & "<br>"
        debugMsg = debugMsg & "Condition: " & condition & "<br>"
        debugMsg = debugMsg & "truePart type: " & TypeName(truePart) & " <br>"
        debugMsg = debugMsg & "falsePart type: " & TypeName(falsePart) & "<br>"
        
        Response.Write "<div style='background:#ffcccc; padding:5px; margin:5px;'>"
        Response.Write debugMsg
        Response.Write "</div>"
        
        IIf = "[Error]"
        Err.Clear
    End If
End Function

' Hàm làm sạch đường dẫn
Function CleanFilePath(folder, prefix, timestamp, token)
    Dim cleanName
    cleanName = prefix & "_" & timestamp & "_" & token
    ' Loại bỏ các ký tự không hợp lệ
    cleanName = Replace(cleanName, "/", "_")
    cleanName = Replace(cleanName, ":", "_")
    cleanName = Replace(cleanName, " ", "_")
    cleanName = Replace(cleanName, "\", "_")
    cleanName = Replace(cleanName, "?", "_")
    cleanName = Replace(cleanName, "*", "_")
    cleanName = Replace(cleanName, """", "_")
    cleanName = Replace(cleanName, "<", "_")
    cleanName = Replace(cleanName, ">", "_")
    cleanName = Replace(cleanName, "|", "_")
    CleanFilePath = folder & "\" & cleanName
End Function

' Biến toàn cục
Dim SITE_NAME
SITE_NAME = "ASP Classic Training - Lab 1"
%>
