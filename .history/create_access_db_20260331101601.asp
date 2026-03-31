<!--#include file="includes/common.inc"-->
<%
'===================================================
' Script tự động tạo Access database
'===================================================

Dim dbPath, fso, conn, sql

dbPath = Server.MapPath("db/training_access.mdb")
Set fso = Server.CreateObject("Scripting.FileSystemObject")

' Kiểm tra database đã tồn tại chưa
If fso.FileExists(dbPath) Then
    Response.Write "Database already exists at: " & dbPath & "<br>"
    Response.Write "<a href='products_list.asp'>Go to Products List</a>"
    Response.End
End If

' Tạo file database rỗng
' Lưu ý: Cần ADOX library để tạo MDB file
On Error Resume Next

' Tạo database bằng ADOX
Dim cat
Set cat = Server.CreateObject("ADOX.Catalog")
cat.Create "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & dbPath

If Err.Number <> 0 Then
    Response.Write "Error creating database: " & Err.Description & "<br>"
    Response.Write "Please create the database manually using Microsoft Access.<br>"
    Response.Write "Follow the instructions above."
    Response.End
End If

Set cat = Nothing

' Kết nối và tạo bảng
Set conn = Server.CreateObject("ADODB.Connection")
conn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & dbPath

' Tạo bảng products
sql = "CREATE TABLE products (" & _
      "product_id COUNTER PRIMARY KEY, " & _
      "name TEXT(200) NOT NULL, " & _
      "category TEXT(100), " & _
      "price CURRENCY, " & _
      "created_at DATETIME DEFAULT Now()" & _
      ")"
conn.Execute sql

' Tạo bảng orders
sql = "CREATE TABLE orders (" & _
      "order_id COUNTER PRIMARY KEY, " & _
      "product_id LONG NOT NULL, " & _
      "qty LONG NOT NULL, " & _
      "total_price CURRENCY, " & _
      "created_at DATETIME DEFAULT Now()" & _
      ")"
conn.Execute sql

' Chèn dữ liệu mẫu
Dim products
products = Array( _
    Array("Áo thun nam - Cotton 100%", "Thời trang nam", 29.99), _
    Array("Quần jean nữ cao cấp", "Thời trang nữ", 79.99), _
    Array("Máy tính xách tay Dell XPS 13", "Điện tử", 1299.99), _
    Array("Điện thoại Samsung Galaxy S24", "Điện tử", 899.99), _
    Array("Sách 'Lập trình ASP Classic'", "Sách", 49.99), _
    Array("Tai nghe không dây Sony WH-1000XM5", "Phụ kiện", 299.99), _
    Array("Bàn phím cơ Logitech MX Mechanical", "Phụ kiện", 159.99), _
    Array("Chuột không dây Logitech MX Master 3S", "Phụ kiện", 89.99), _
    Array("Màn hình Dell UltraSharp 27\" 4K", "Điện tử", 599.99), _
    Array("Ổ cứng SSD Samsung 1TB", "Linh kiện", 129.99) _
)

For i = 0 To UBound(products)
    sql = "INSERT INTO products (name, category, price) VALUES ('" & _
          Replace(products(i)(0), "'", "''") & "', '" & _
          Replace(products(i)(1), "'", "''") & "', " & _
          products(i)(2) & ")"
    conn.Execute sql
Next

conn.Close
Set conn = Nothing

Response.Write "<h2>✅ Database created successfully!</h2>"
Response.Write "Location: " & dbPath & "<br>"
Response.Write "Products added: " & (UBound(products) + 1) & "<br>"
Response.Write "<a href='products_list.asp'>Go to Products List</a>"
%>