# 🚀 Google Workspace Automation: CRM Sales & Contract Generator

## 📌 Overview
This repository contains a core module extracted from a custom **Low-Code CRM** built entirely on the Google Workspace ecosystem. It demonstrates how to handle complex relational business logic and automate document generation using **Google Apps Script**.

## 💡 Business Value (The "Why")
In many sales environments (like automotive or real estate dealerships), closing a sale requires generating complex legal contracts manually, leading to human error and wasted time. 

This module solves that by:
1. Processing the sales transaction and calculating totals.
2. Synchronizing inventory across multiple physical locations in real-time.
3. Automatically injecting the transaction data into a Google Docs template.
4. Exporting a clean, uneditable PDF contract ready for the client's signature.
5. Deleting temporary files to maintain Google Drive architecture clean.

## 🛠️ Tech Stack & APIs Used
* **Google Apps Script (ES6)**
* **SpreadsheetApp API:** For relational database operations (CRUD).
* **DriveApp API:** For file management and folder routing.
* **DocumentApp API:** For dynamic text replacement and PDF conversion.

## 👨‍💻 Architecture Highlights
* **Clean Code:** Clear separation of concerns between database transactions and document rendering.
* **Error Handling:** Implemented `try...catch` blocks for robust API interactions.
* **Sanitized:** Private IDs, tokens, and client data have been removed for public display.

---
*Developed by [Tu Nombre] - Transforming operational bottlenecks into automated software solutions.*
