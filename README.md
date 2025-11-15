# Generate Yearly Report – UiPath REFramework Project

## 📌 Project Overview
**Generate Yearly Report** is a UiPath automation project developed as part of the UiPath RPA Developer Professional training.  
The goal of this automation is to extract monthly performance reports for each vendor from ACME System 1, merge them into a single **Yearly Report PDF**, upload it to the platform, and update the corresponding Work Item.  
The workflow is fully implemented using the **Robotic Enterprise Framework (REFramework)** for reliability and scalability.

---

## 🧠 Objective
- Log in to **ACME System 1**
- Navigate to the **Work Items** section
- Filter for work items of type **WI4**
- Extract and process each Work Item individually
- Download monthly reports for the specific vendor and year
- Merge all monthly reports into one consolidated **Yearly Report**
- Upload the merged document to the Work Item
- Update the Work Item status and add confirmation comments


---

## 🚀 Process Workflow

### **1. Initialization**
- Loads settings from `Config.xlsx`
- Opens ACME System 1
- Logs into the platform
- Prepares folders for monthly and yearly reports

### **2. Get Transaction Data**
- Retrieves `WI4` items with status `Open`
- Extracts Vendor ID, Year, and details from the Work Item Description

### **3. Process Transaction**
- Navigates to the **Reports** section
- Downloads all monthly vendor reports (January → December)
- Ensures all reports are saved in the designated folder
- Merges all monthly Excel files into a **single Yearly Report**
- Saves the consolidated report (Excel or PDF depending on automation design)
- Uploads the final report back into the Work Item
- Adds a confirmation comment in ACME

### **4. End Process**
- Logs out and closes the browser
- Cleans up temporary files if needed

---

## 🛠️ Key Features
- Complete implementation using **REFramework**
- Automatic monthly report downloading
- File merging using:
  - Excel Application Scope
  - Workbook Read/Write
  - Orchestrator assets
- Robust exception handling with retries
- Web automation and secure credential management
- Status update to ACME Work Items

---

## 🔧 Technologies & Activities Used
- UiPath Studio
- Robotic Enterprise Framework
- Excel Application Scope
- Read Range / Append Range
- Merge Data Tables (if used)
- Browser automation
- System.IO file handling
- Orchestrator Assets for credentials

---

## 🧪 Prerequisites
- UiPath Studio installed
- ACME System 1 account
- Credentials available via Orchestrator or Config.xlsx
- Monthly reports available on ACME Reports page
- Chrome/Edge with UiPath browser extension

---

## ➕ How to Run
1. Open project in UiPath Studio  
2. Ensure the Config sheet paths are correct  
3. Update credentials in:
   - Orchestrator Asset (preferred)  
   - Or Config.xlsx  
4. Run **Main.xaml**  
5. Check ACME Work Item for:
   - Uploaded yearly report  
   - Updated status  
   - Confirmation comment  

---

## 🎯 Learning Outcomes
- Mastering REFramework for multi-step processes  
- Working with dynamic file downloads  
- Excel automation and data merging  
- Using transaction logic for multi-item processing  
- Uploading documents through web UI automation  



