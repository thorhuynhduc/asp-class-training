# Lab 6: Classic ASP Advanced Features

## 📚 Overview

This lab focuses on implementing advanced features in a Classic ASP application. The goal is to build a robust system that demonstrates a deep understanding of application lifecycle management, asynchronous client-server communication, database operations with Microsoft Access, and modern web development practices like infinite scrolling and safe data import/export.

## 🎯 Learning Objectives

By completing this lab, you will be able to:

- Master **Global.asa** for managing Application and Session lifecycles.
- Implement **AJAX** using `XMLHttpRequest`/`Fetch` for dynamic page updates without full reloads.
- Connect to and perform CRUD operations on **Microsoft Access (.mdb/.accdb)** databases using ADODB.
- Handle **UTF-8 with BOM** correctly for safe import/export of CSV files.
- Build an **infinite scrolling** mechanism to efficiently load and display large datasets.

---

## 1️⃣ Functional Requirements

### A. Global.asa & Session/Application Management

The `global.asa` file is the central point for managing application-level events.

- **`Application_OnStart`**: Initializes global variables (e.g., `Application("app_name") = "Classic ASP Lab 6"`).
- **`Session_OnStart`**: Sets default session variables or logs user session start events.
- **`Session_OnEnd`**: Performs cleanup or logging when a user's session ends.

### B. AJAX Integration for Infinite Scrolling

- **`products_list.asp`**: The main page that displays a list of products.
- **Infinite Scroll**: When the user scrolls to the bottom of the page, an AJAX call is triggered.
- **AJAX Handler (`ajax_handler.asp`)**: An endpoint that accepts a `page` or `offset` parameter and returns a JSON object containing the next batch of data (e.g., 50-100 rows).
- **Client-Side**: JavaScript (using `fetch` or `XMLHttpRequest`) appends the new rows to the HTML table, creating a seamless scrolling experience.

### C. Microsoft Access Database

- **Database File**: `db/training_access.mdb`
- **Tables**: A sample `products` table is used for demonstration.
    ```sql
    CREATE TABLE products (
        product_id AUTOINCREMENT PRIMARY KEY,
        name TEXT(255) NOT NULL,
        category TEXT(100),
        price CURRENCY
    );