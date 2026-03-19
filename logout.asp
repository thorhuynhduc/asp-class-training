<!--#include file="includes/common.inc"-->
<!--#include file="includes/auth.inc"-->
<%
' Ghi log
'InsertLog "lab2", "User logged out: " & Session("username"), "INFO"

' Đăng xuất
Call Logout()

' Chuyển hướng về trang login
Response.Redirect "login.asp?msg=loggedout"
%>