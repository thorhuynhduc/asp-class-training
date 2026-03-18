<!--#include file="includes/common.inc"-->
<!--#include file="includes/db.inc"-->
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title><%= SafeOutput(SITE_NAME) %> - Upload Users</title>
    <style>
        body {
            font-family: Arial, sans-serif;
            max-width: 800px;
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
        .info-box {
            background-color: #e3f2fd;
            border-left: 4px solid #2196F3;
            padding: 15px;
            margin: 20px 0;
            border-radius: 4px;
        }
        .info-box h3 {
            margin-top: 0;
            color: #1976D2;
        }
        .upload-form {
            margin: 30px 0;
            padding: 20px;
            background-color: #f9f9f9;
            border-radius: 5px;
        }
        .form-group {
            margin-bottom: 20px;
        }
        label {
            display: block;
            margin-bottom: 8px;
            font-weight: bold;
            color: #555;
        }
        input[type="file"] {
            padding: 10px;
            border: 1px solid #ddd;
            border-radius: 4px;
            width: 100%;
            box-sizing: border-box;
        }
        .btn-upload {
            background-color: #4CAF50;
            color: white;
            padding: 12px 24px;
            border: none;
            border-radius: 4px;
            cursor: pointer;
            font-size: 16px;
            transition: background-color 0.3s;
        }
        .btn-upload:hover {
            background-color: #45a049;
        }
        .csv-sample {
            font-family: monospace;
            background-color: #f5f5f5;
            padding: 10px;
            border-radius: 4px;
            border: 1px solid #ddd;
        }
        .nav-links {
            margin-top: 30px;
            padding-top: 20px;
            border-top: 1px solid #e0e0e0;
        }
        .nav-links a {
            margin-right: 15px;
            color: #2196F3;
            text-decoration: none;
        }
    </style>
</head>
<body>
    <div class="container">
        <h1>Upload Users CSV</h1>
        
        <div class="info-box">
            <h3>📋 Hướng dẫn:</h3>
            <p>Upload file CSV với định dạng header:</p>
            <div class="csv-sample">
                username,email,created_at,status<br>
                john_doe,john@example.com,2024-01-15,active<br>
                jane_smith,jane@example.com,2024-01-16,inactive
            </div>
        </div>
        
        <form action="import_users_demo.asp" method="post" enctype="multipart/form-data" class="upload-form">
            <div class="form-group">
                <label for="csvFile">Chọn file CSV:</label>
                <input type="file" name="csvFile" id="csvFile" accept=".csv" required>
            </div>
            
            <button type="submit" class="btn-upload">📤 Upload và Parse CSV</button>
        </form>
        
        <div class="nav-links">
            <a href="Default.asp">← Back to Hello</a>
            <a href="import_users_demo.asp">View Import Results</a>
        </div>
    </div>
</body>
</html>