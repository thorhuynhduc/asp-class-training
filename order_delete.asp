<!--#include file="includes/common.inc"-->
<!--#include file="includes/db.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/pagination.inc"-->
<%
If Not IsAuthenticated() Then
    Response.Redirect "login.asp?error=notloggedin"
End If

Dim orderId
orderId = Request.QueryString("order_id")

If Not IsNumeric(orderId) Then
    Response.Redirect "orders_list.asp?error=invalidid"
End If

If DeleteOrder(CLng(orderId)) Then
    WriteLog "lab3", "Order deleted: " & orderId
    Response.Redirect "orders_list.asp?msg=deleted"
Else
    Response.Redirect "orders_list.asp?error=deletefailed"
End If
%>