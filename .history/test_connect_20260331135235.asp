<%
' Tạo connection object
Dim conn
Set conn = Server.CreateObject("ADODB.Connection")

' Connection string cho Access .accdb
Dim connString
connString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & Server.MapPath("db/training_access.accdb") & ";"

' Mở kết nối
conn.Open connString

' Kiểm tra kết nối
If conn.State = 1 Then ' adStateOpen = 1
    Response.Write "✅ Kết nối Access thành công!"
Else
    Response.Write "❌ Kết nối thất bại!"
End If

' Đóng kết nối
conn.Close
Set conn = Nothing
%>