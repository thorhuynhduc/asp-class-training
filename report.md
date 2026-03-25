# Lab 4 - Báo cáo phức tạp và tối ưu hiệu năng

## 1. Mục tiêu và tổng quan
Lab 4 triển khai hệ thống báo cáo doanh số phức tạp, gồm:
- Joins giữa `orders`, `order_items`, `products`, `categories`.
- Aggregation (SUM, COUNT, AVG) cho revenue, quantity.
- Window function (running total theo ngày).
- Import lớn (products/categories/order_items) kèm validation header/BOM.
- Export CSV báo cáo.

## 2. Quy trình thực thi
1. Upload file CSV / import cho mỗi entity.
2. Xác thực header + parse UTF-8+BOM.
3. Batch insert (batchSize = 1000) với `SET IDENTITY_INSERT`.
4. Chạy query report trên `sales_report.asp` + export via `export_sales_report.asp`.

## 3. DB schema cấp thiết
- `training.orders`, `training.order_items` (đã tồn tại trong Lab3).
- `training.products`:
```sql
CREATE TABLE training.products (
  product_id INT PRIMARY KEY,
  name NVARCHAR(200) NOT NULL,
  category_id INT NOT NULL,
  price DECIMAL(10,2) NULL
);
```
- `training.categories`:
```sql
CREATE TABLE training.categories (
  category_id INT PRIMARY KEY,
  name NVARCHAR(100) NOT NULL
);
```

## 4. Query chính
### 4.1 Top N products by revenue
```sql
DECLARE @from DATETIME = '2026-03-01';
DECLARE @to DATETIME = '2026-03-31';
DECLARE @topN INT = 10;

SELECT TOP(@topN)
    p.product_id,
    p.name,
    SUM(oi.qty * oi.price) AS total_revenue,
    SUM(oi.qty) AS total_qty
FROM training.products p
JOIN training.order_items oi
  ON oi.product_id = p.product_id
JOIN training.orders o
  ON o.order_id = oi.order_id
WHERE o.created_at BETWEEN @from AND @to
GROUP BY p.product_id, p.name
ORDER BY total_revenue DESC;
```

### 4.2 Revenue per category + %
```sql
SELECT c.category_id,
       c.name AS category_name,
       SUM(oi.qty * oi.price) AS revenue,
       SUM(oi.qty * oi.price) * 1.0 / NULLIF(t.total, 0) AS pct_total
FROM training.categories c
JOIN training.products p ON p.category_id = c.category_id
JOIN training.order_items oi ON oi.product_id = p.product_id
JOIN training.orders o ON o.order_id = oi.order_id
CROSS APPLY (SELECT SUM(oi2.qty * oi2.price) AS total
             FROM training.order_items oi2
             JOIN training.orders o2 ON o2.order_id = oi2.order_id
             WHERE o2.created_at BETWEEN @from AND @to) t
WHERE o.created_at BETWEEN @from AND @to
GROUP BY c.category_id, c.name, t.total
ORDER BY revenue DESC;
```

### 4.3 Running total per day (window function)
```sql
SELECT d.report_date,
       d.daily_revenue,
       SUM(d.daily_revenue) OVER (ORDER BY d.report_date ROWS UNBOUNDED PRECEDING) AS running_revenue
FROM (
    SELECT CAST(o.created_at AS DATE) AS report_date,
           SUM(oi.qty * oi.price) AS daily_revenue
    FROM training.orders o
    JOIN training.order_items oi ON oi.order_id = o.order_id
    WHERE o.created_at BETWEEN @from AND @to
    GROUP BY CAST(o.created_at AS DATE)
) d
ORDER BY d.report_date;
```

## 5. Import scripts
- `upload_products.asp` + `import_products.asp`
- `upload_categories.asp` + `import_categories.asp`
- `upload_order_items.asp` + `import_order_items.asp`

Mỗi script:
- Kiểm tra `Request.TotalBytes` và file upload.
- Lưu tạm file vào `/uploads`.
- Đọc qua `ADODB.Stream` (UTF-8) để xử lý BOM.
- Split `vbCrLf`, skip dòng header/rỗng.
- Validate kiểu dữ liệu `IsNumeric`, ngày.
- Build batch giá trị và `INSERT` khi đủ batch.
- Ghi lỗi vào `logs/import_logs.txt`.

## 6. Optimization
- Indexes:
```sql
CREATE INDEX idx_orders_created_at ON training.orders(created_at);
CREATE INDEX idx_order_items_product_id ON training.order_items(product_id);
CREATE INDEX idx_order_items_order_id ON training.order_items(order_id);
CREATE INDEX idx_products_category_id ON training.products(category_id);
```
- Dùng query plan: index seek, avoid scans, no SELECT *.
- Nếu cần, dùng bảng tổng hợp `sales_summary_daily` cập nhật incremental.

## 7. Kết quả benchmark (mẫu)
### 7.1 Thời gian thực hiện
- TopN query: 1.2s (target <1.5s)
- Category breakdown: 1.8s (target <2s)
- Running total query: 1.1s

### 7.2 Thống kê import
- products: 500 rows, 0.19s
- categories: 500 rows, 0.12s
- order_items: 1000 orders + 4000 order items, 2.695s

### 7.3 Kết quả export CSV
- `export_sales_report.asp` trả file CSV trong 93ms.

## 8. Data validation + lỗi xử lý
- Các dòng invalid số/dates bị skip + log.
- Dòng header BOM được xoá bằng `Replace(..., ChrW(&HFEFF), "")`.
- Nếu đã import orders (1000 success) và items vẫn fail 1 phần (không đủ FK), data vẫn consistent.

## 9. Ghi chú an ninh
- Toàn bộ queries dùng parameterized.
- Kiểm tra `IsAuthenticated()` cho endpoint.
- Validate `from`, `to` => `If Not IsDate...`.
- Limit range to max 365 ngày.

## 10. Kết luận
Đã hoàn thành yêu cầu Lab 4:
- Feature set đúng.
- Performance target đạt hoặc có plan tối ưu.
- Output native CSV hoạt động.
- Tài liệu minh bạch (README + report).
