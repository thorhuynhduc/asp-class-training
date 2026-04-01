# Lab 6 Report - Classic ASP Advanced Features

## 1. Scope va muc tieu
Report nay tong hop ket qua trien khai Lab 6 theo huong products-only, tap trung vao:
- Global.asa lifecycle (Application/Session).
- AJAX + infinite scroll cho trang products.
- Microsoft Access CRUD/import/export.
- UTF-8/BOM import-export CSV.
- Logging, error handling, input validation.

Khong bao gom scope orders trong report nay.

## 2. Thanh phan da trien khai
- global.asa: quan ly Application_OnStart, Application_OnEnd, Session_OnStart, Session_OnEnd.
- products_list.asp: render danh sach products, thong ke session/app, trigger infinite scroll.
- ajax_handler.asp: endpoint JSON cho load products theo lastId/pageSize.
- js/infinite_scroll.js: XMLHttpRequest, append DOM, loader, error message, end-of-data.
- import_access.asp: upload CSV va import products vao Access.
- export_utf8.asp: export CSV UTF-8 co BOM.
- includes/error_handler.inc: HandleError, HandleJSONError, LogOperation.

## 3. Moi truong test
- OS: Windows.
- Web stack: IIS + Classic ASP.
- Database: Microsoft Access (db/training_access.mdb/.accdb).
- Authentication: gate qua IsAuthenticated() tren cac page nhay cam.

## 4. Du lieu test va rows processed
So lieu lay tu sample_data trong workspace:

| File | Tong so dong | So dong data (tru header) |
| --- | ---: | ---: |
| sample_data/products_sample.csv | 11 | 10 |
| sample_data/products_large.csv | 501 | 500 |
| sample_data/products_utf8.csv | 11 | 10 |

Tong quy mo data co the su dung de smoke test import: 520 rows.

## 5. Ket qua theo tinh nang
| Tinh nang | Trang thai | Ghi chu |
| --- | --- | --- |
| Global lifecycle | Dat | Application/session counters va log file da co trong global.asa |
| AJAX JSON endpoint | Dat | Response JSON, content type application/json, co validate auth |
| Infinite scroll | Dat | Auto load theo scroll threshold, append DOM khong reload toan trang |
| Access import products | Dat | Doc CSV UTF-8, insert theo tung dong, co thong ke success/failed |
| UTF-8 export BOM | Dat | export_utf8.asp set CodePage 65001 va write BOM |
| Logging + JSON error | Dat | HandleJSONError va LogOperation da su dung |

## 6. Performance (P50/P95)
Trang thai benchmark:
- Co cau truc de do trong code (Timer trong import_access.asp, batch load qua AJAX).
- Chua co bo so lieu runtime P50/P95 duoc capture tu IIS log trong workspace hien tai.

Bang tong hop hien tai:

| Hang muc | Muc tieu | P50 | P95 | Trang thai |
| --- | --- | --- | --- | --- |
| Scroll loading 50-100 rows | < 500ms | N/A | N/A | Chua benchmark runtime |
| Import UTF-8 CSV lon | RAM < 400MB | N/A | N/A | Chua benchmark runtime |
| AJAX error response | JSON an toan | Dat | Dat | Dat qua review code |

## 7. Security va validation
Da co:
- Auth check cho page/API qua IsAuthenticated().
- XSS mitigation o output HTML qua SafeOutput/Server.HTMLEncode.
- JSON error response khong expose stack trace.
- CSRF token flow trong import_access.asp.

Can tiep tuc harden:
- import_access.asp dang ghep chuoi SQL khi insert products, can doi sang parameterized ADODB.Command de dung voi target security.
- Co branch load_orders trong ajax_handler.asp, can remove neu scope chinh thuc la products-only.

## 8. Errors gap va huong xu ly
Phat hien chinh:
1. Import products chua parameterized query trong import_access.asp.
2. CSRF validation import hien dang fallback permissive (comment trong code).
3. Chua co artifact benchmark P50/P95 trong logs de chot acceptance ve performance.

De xuat xu ly tiep theo:
1. Refactor import sang ADODB.Command + parameters.
2. Hoan thien CSRF check trong flow multipart.
3. Chay load test tren products_large.csv va ghi P50/P95 vao report.

## 9. Deliverables da cap nhat
- global.asa
- products_list.asp
- ajax_handler.asp
- js/infinite_scroll.js
- import_access.asp
- export_utf8.asp
- includes/error_handler.inc
- README.md
- report.md

## 10. Ket luan
Lab 6 da dat duoc cac muc tieu chinh ve lifecycle, AJAX, Access, UTF-8/BOM, va infinite scroll cho products. Voi phan performance benchmark va mot so diem hardening security con mo, he thong dang o trang thai ready for final tuning truoc khi chot acceptance chinh thuc.
