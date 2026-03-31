<!--#include file="includes/common.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/error_handler.inc"-->
<%
'===================================================
' Upload Access - Upload CSV và import vào Access
'===================================================

If Not IsAuthenticated() Then
    Response.Redirect "login.asp?error=notloggedin"
End If

' Lấy CSRF token
Dim csrfToken
csrfToken = GenerateCSRFToken()
%>
<!DOCTYPE html>
<html lang="vi">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Upload CSV to Access</title>
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        body {
            font-family: 'Segoe UI', Arial, sans-serif;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            min-height: 100vh;
            padding: 20px;
        }
        .container {
            max-width: 1000px;
            margin: 0 auto;
        }
        .header {
            background: white;
            color: #667eea;
            padding: 30px;
            border-radius: 15px 15px 0 0;
            text-align: center;
        }
        .content {
            background: white;
            padding: 30px;
            border-radius: 0 0 15px 15px;
            box-shadow: 0 10px 40px rgba(0,0,0,0.1);
        }
        .info-box {
            background: #e3f2fd;
            border-left: 4px solid #2196F3;
            padding: 20px;
            margin: 20px 0;
            border-radius: 8px;
        }
        .info-box h3 {
            color: #1976D2;
            margin-bottom: 10px;
        }
        .csv-sample {
            background: #1e1e1e;
            color: #d4d4d4;
            padding: 15px;
            border-radius: 8px;
            font-family: 'Courier New', monospace;
            font-size: 12px;
            overflow-x: auto;
            margin: 15px 0;
        }
        .upload-area {
            border: 2px dashed #ddd;
            border-radius: 10px;
            padding: 40px;
            text-align: center;
            margin: 20px 0;
            transition: all 0.3s;
            cursor: pointer;
        }
        .upload-area:hover {
            border-color: #667eea;
            background: #f8f9fa;
        }
        .upload-area.drag-over {
            border-color: #4caf50;
            background: #e8f5e9;
        }
        input[type="file"] {
            display: none;
        }
        .upload-icon {
            font-size: 48px;
            margin-bottom: 10px;
        }
        .btn {
            padding: 12px 28px;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            border: none;
            border-radius: 8px;
            cursor: pointer;
            font-size: 16px;
            font-weight: 600;
            transition: transform 0.2s;
        }
        .btn:hover {
            transform: translateY(-2px);
            box-shadow: 0 5px 15px rgba(102, 126, 234, 0.4);
        }
        .btn-secondary {
            background: #6c757d;
        }
        .btn-success {
            background: #28a745;
        }
        .file-info {
            background: #f8f9fa;
            padding: 15px;
            border-radius: 8px;
            margin: 15px 0;
            display: none;
        }
        .file-info.show {
            display: block;
        }
        .progress-bar {
            width: 100%;
            height: 20px;
            background: #e0e0e0;
            border-radius: 10px;
            overflow: hidden;
            margin: 15px 0;
            display: none;
        }
        .progress-bar.show {
            display: block;
        }
        .progress-fill {
            width: 0%;
            height: 100%;
            background: linear-gradient(90deg, #4caf50, #8bc34a);
            transition: width 0.3s;
            border-radius: 10px;
        }
        .stats {
            display: grid;
            grid-template-columns: repeat(4, 1fr);
            gap: 15px;
            margin: 20px 0;
        }
        .stat-card {
            background: #f8f9fa;
            padding: 15px;
            text-align: center;
            border-radius: 8px;
        }
        .stat-value {
            font-size: 24px;
            font-weight: bold;
            color: #667eea;
        }
        .stat-label {
            font-size: 12px;
            color: #666;
            margin-top: 5px;
        }
        .error-message {
            background: #ffebee;
            color: #c62828;
            padding: 15px;
            border-radius: 8px;
            margin: 15px 0;
            border-left: 4px solid #f44336;
            display: none;
        }
        .success-message {
            background: #e8f5e9;
            color: #2e7d32;
            padding: 15px;
            border-radius: 8px;
            margin: 15px 0;
            border-left: 4px solid #4caf50;
            display: none;
        }
        .nav-links {
            margin-top: 30px;
            padding-top: 20px;
            border-top: 1px solid #e0e0e0;
            text-align: center;
        }
        .nav-links a {
            margin: 0 10px;
            color: #667eea;
            text-decoration: none;
        }
        table {
            width: 100%;
            border-collapse: collapse;
            margin: 15px 0;
            font-size: 13px;
        }
        th, td {
            padding: 8px;
            text-align: left;
            border-bottom: 1px solid #e0e0e0;
        }
        th {
            background: #f8f9fa;
            font-weight: 600;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>📤 Upload CSV to Microsoft Access</h1>
            <p>Import products and orders from CSV files into Access database</p>
        </div>
        
        <div class="content">
            <!-- Info Box -->
            <div class="info-box">
                <h3>📋 Hướng dẫn</h3>
                <p>File CSV phải có header đúng định dạng:</p>
                
                <h4>Products CSV:</h4>
                <div class="csv-sample">
product_id,name,category,price,created_at<br>
1,Áo thun nam - Cotton 100%,Thời trang nam,29.99,2024-01-15 10:30:00<br>
2,Quần jean nữ cao cấp,Thời trang nữ,79.99,2024-01-16 14:20:00
                </div>
                
                <h4>Orders CSV:</h4>
                <div class="csv-sample">
order_id,product_id,qty,total_price,created_at<br>
1,1,2,59.98,2024-01-15 10:30:00<br>
2,2,1,79.99,2024-01-16 14:20:00
                </div>
                
                <p><small>⚠️ Lưu ý: File phải có encoding UTF-8. product_id và order_id có thể để trống để tự động tạo.</small></p>
            </div>
            
            <!-- Upload Form -->
            <form id="uploadForm" method="post" action="import_access.asp" enctype="multipart/form-data">
                <input type="hidden" name="csrf_token" value="<%= csrfToken %>">
                
                <!-- Products Upload -->
                <div class="upload-area" data-type="products">
                    <div class="upload-icon">📄</div>
                    <h3>Products CSV</h3>
                    <p>Click or drag and drop file here</p>
                    <input type="file" name="productsFile" accept=".csv" id="productsFile">
                    <small>Supported: .csv (max 50MB)</small>
                </div>
                
                <!-- Orders Upload -->
                <div class="upload-area" data-type="orders">
                    <div class="upload-icon">📦</div>
                    <h3>Orders CSV</h3>
                    <p>Click or drag and drop file here</p>
                    <input type="file" name="ordersFile" accept=".csv" id="ordersFile">
                    <small>Supported: .csv (max 50MB)</small>
                </div>
                
                <!-- File Info -->
                <div id="fileInfo" class="file-info">
                    <h4>Selected Files:</h4>
                    <div id="selectedFiles"></div>
                </div>
                
                <!-- Progress Bar -->
                <div id="progressBar" class="progress-bar">
                    <div class="progress-fill" id="progressFill"></div>
                </div>
                
                <!-- Buttons -->
                <div style="text-align: center; margin-top: 20px;">
                    <button type="button" class="btn btn-secondary" onclick="clearFiles()">🗑️ Clear All</button>
                    <button type="submit" class="btn" id="uploadBtn" disabled>🚀 Start Import</button>
                </div>
            </form>
            
            <!-- Results Area -->
            <div id="errorMessage" class="error-message"></div>
            <div id="successMessage" class="success-message"></div>
            
            <!-- Quick Stats -->
            <div class="stats" id="stats" style="display: none;">
                <div class="stat-card">
                    <div class="stat-value" id="statProcessed">0</div>
                    <div class="stat-label">Processed</div>
                </div>
                <div class="stat-card">
                    <div class="stat-value" id="statSuccess">0</div>
                    <div class="stat-label">Success</div>
                </div>
                <div class="stat-card">
                    <div class="stat-value" id="statFailed">0</div>
                    <div class="stat-label">Failed</div>
                </div>
                <div class="stat-card">
                    <div class="stat-value" id="statTime">0s</div>
                    <div class="stat-label">Time</div>
                </div>
            </div>
            
            <!-- Navigation -->
            <div class="nav-links">
                <a href="products_list.asp">🛍️ View Products</a>
                <a href="orders_list.asp">📦 View Orders</a>
                <a href="export_utf8.asp">📥 Export CSV</a>
                <a href="create_access_db.asp">🔧 Create Database</a>
            </div>
        </div>
    </div>
    
    <script>
        //===================================================
        // File Upload Handler
        //===================================================
        
        let selectedFiles = {
            products: null,
            orders: null
        };
        
        // Upload areas
        const uploadAreas = document.querySelectorAll('.upload-area');
        
        uploadAreas.forEach(area => {
            const fileInput = area.querySelector('input[type="file"]');
            const type = area.dataset.type;
            
            // Click to upload
            area.addEventListener('click', () => {
                fileInput.click();
            });
            
            // File selection
            fileInput.addEventListener('change', (e) => {
                const file = e.target.files[0];
                if (file) {
                    selectedFiles[type] = file;
                    updateFileInfo();
                    updateUploadButton();
                    
                    // Update area style
                    area.style.borderColor = '#4caf50';
                    area.style.background = '#e8f5e9';
                }
            });
            
            // Drag and drop
            area.addEventListener('dragover', (e) => {
                e.preventDefault();
                area.classList.add('drag-over');
            });
            
            area.addEventListener('dragleave', () => {
                area.classList.remove('drag-over');
            });
            
            area.addEventListener('drop', (e) => {
                e.preventDefault();
                area.classList.remove('drag-over');
                
                const file = e.dataTransfer.files[0];
                if (file && file.name.endsWith('.csv')) {
                    selectedFiles[type] = file;
                    fileInput.files = e.dataTransfer.files;
                    updateFileInfo();
                    updateUploadButton();
                    area.style.borderColor = '#4caf50';
                    area.style.background = '#e8f5e9';
                } else {
                    showError('Please upload a CSV file');
                }
            });
        });
        
        // Update file info display
        function updateFileInfo() {
            const fileInfo = document.getElementById('fileInfo');
            const selectedFilesDiv = document.getElementById('selectedFiles');
            
            let html = '';
            if (selectedFiles.products) {
                html += `<p><strong>Products:</strong> ${selectedFiles.products.name} (${formatBytes(selectedFiles.products.size)})</p>`;
            }
            if (selectedFiles.orders) {
                html += `<p><strong>Orders:</strong> ${selectedFiles.orders.name} (${formatBytes(selectedFiles.orders.size)})</p>`;
            }
            
            if (html) {
                selectedFilesDiv.innerHTML = html;
                fileInfo.classList.add('show');
            } else {
                fileInfo.classList.remove('show');
            }
        }
        
        // Update upload button state
        function updateUploadButton() {
            const uploadBtn = document.getElementById('uploadBtn');
            uploadBtn.disabled = !(selectedFiles.products || selectedFiles.orders);
        }
        
        // Clear all files
        function clearFiles() {
            selectedFiles = { products: null, orders: null };
            
            // Clear file inputs
            document.getElementById('productsFile').value = '';
            document.getElementById('ordersFile').value = '';
            
            // Reset areas
            uploadAreas.forEach(area => {
                area.style.borderColor = '#ddd';
                area.style.background = '';
            });
            
            updateFileInfo();
            updateUploadButton();
            hideMessages();
        }
        
        // Format bytes
        function formatBytes(bytes) {
            if (bytes === 0) return '0 Bytes';
            const k = 1024;
            const sizes = ['Bytes', 'KB', 'MB', 'GB'];
            const i = Math.floor(Math.log(bytes) / Math.log(k));
            return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
        }
        
        // Show error message
        function showError(message) {
            const errorDiv = document.getElementById('errorMessage');
            errorDiv.innerHTML = message;
            errorDiv.style.display = 'block';
            
            setTimeout(() => {
                errorDiv.style.display = 'none';
            }, 5000);
        }
        
        // Show success message
        function showSuccess(message) {
            const successDiv = document.getElementById('successMessage');
            successDiv.innerHTML = message;
            successDiv.style.display = 'block';
            
            setTimeout(() => {
                successDiv.style.display = 'none';
            }, 5000);
        }
        
        // Hide messages
        function hideMessages() {
            document.getElementById('errorMessage').style.display = 'none';
            document.getElementById('successMessage').style.display = 'none';
        }
        
        // Form submission with AJAX (optional)
        document.getElementById('uploadForm').addEventListener('submit', function(e) {
            // Show progress bar
            const progressBar = document.getElementById('progressBar');
            const progressFill = document.getElementById('progressFill');
            progressBar.classList.add('show');
            progressFill.style.width = '50%';
            
            // Disable button
            const uploadBtn = document.getElementById('uploadBtn');
            uploadBtn.disabled = true;
            uploadBtn.textContent = '⏳ Importing...';
            
            // Form will submit normally
            // You can add AJAX submission here if needed
        });
        
        // Check for URL parameters (results from import)
        const urlParams = new URLSearchParams(window.location.search);
        if (urlParams.get('success')) {
            showSuccess('Import completed successfully!');
            document.getElementById('stats').style.display = 'grid';
            document.getElementById('statProcessed').textContent = urlParams.get('processed') || '0';
            document.getElementById('statSuccess').textContent = urlParams.get('success') || '0';
            document.getElementById('statFailed').textContent = urlParams.get('failed') || '0';
            document.getElementById('statTime').textContent = urlParams.get('time') || '0s';
        }
        
        if (urlParams.get('error')) {
            showError('Import failed: ' + decodeURIComponent(urlParams.get('error')));
        }
    </script>
</body>
</html>