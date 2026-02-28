const express = require("express");
const bodyParser = require("body-parser");
const XLSX = require("xlsx");
const fs = require("fs");
const path = require("path");

const app = express();
const PORT = 3000;

// Setup middleware
app.use(bodyParser.json());
app.use(express.static("public"));

const MASTER_FILE = "students.xlsx"; 
const LOG_FILE = "logs.xlsx";      

function saveToExcel(lrn) {
    // 1. LOAD THE MASTER LIST
    if (!fs.existsSync(MASTER_FILE)) {
        console.error("❌ Error: students.xlsx not found in the folder!");
        return { success: false, message: "Master list missing" };
    }
    
    const masterLog = XLSX.readFile(MASTER_FILE);
    const masterSheet = masterLog.Sheets[masterLog.SheetNames[0]];
    const students = XLSX.utils.sheet_to_json(masterSheet);

    // 2. FIND THE MATCHING STUDENT
    // We convert both to strings and trim whitespace to ensure a match
    const student = students.find(s => {
        const studentLRN = s.LRN ? String(s.LRN).trim() : "";
        const scannedLRN = lrn ? String(lrn).trim() : "";
        return studentLRN === scannedLRN;
    });

    if (!student) {
        console.log(`⚠️ LRN ${lrn} not found in master list.`);
        return { success: false, message: "Student not found" };
    }

    // 3. PREPARE THE LOG ENTRY
    let logWorkbook;
    let logWorksheet;
    const date = new Date();

    if (fs.existsSync(LOG_FILE)) {
        try {
            logWorkbook = XLSX.readFile(LOG_FILE);
            logWorksheet = logWorkbook.Sheets[logWorkbook.SheetNames[0]];
        } catch (err) {
            console.error("❌ Permission Error: Close logs.xlsx in Excel before scanning!");
            return { success: false, message: "File is open in Excel" };
        }
    } else {
        logWorkbook = XLSX.utils.book_new();
        const headers = [["LRN", "Last Name", "First Name", "Middle Name", "Grade", "Section", "Sex", "Address", "Contact No", "Email Address", "Date", "Time"]];
        logWorksheet = XLSX.utils.aoa_to_sheet(headers);
        XLSX.utils.book_append_sheet(logWorkbook, logWorksheet, "Daily Logs");
    }

    const newRow = [
        String(student.LRN),
        student["Last Name"] || "",
        student["First Name"] || "",
        student["Middle Name"] || "",
        student.Grade || "",
        student.Section || "",
        student.Sex || "",
        student.Address || "",
        student["Contact No"] || "",
        student["Email Address"] || "",
        date.toLocaleDateString(),
        date.toLocaleTimeString()
    ];

    XLSX.utils.sheet_add_aoa(logWorksheet, [newRow], { origin: -1 });
    
    try {
        XLSX.writeFile(logWorkbook, LOG_FILE);
        console.log(`✅ Success: ${student["Last Name"]}, ${student["First Name"]} logged.`);
    } catch (err) {
        console.error("❌ Error writing to logs.xlsx. Ensure the file is closed.");
        return { success: false, message: "Save failed" };
    }
    
    return { success: true, student };
}

// Routes
app.post("/scan", (req, res) => {
    const { lrn } = req.body;
    console.log(`📡 Scan received for LRN: ${lrn}`);
    const result = saveToExcel(lrn);
    res.json(result);
});

// Start Server
app.listen(PORT, "0.0.0.0", () => {
    console.log(`\n SCANNER SERVER ACTIVE`);
    console.log(` Folder: ${process.cwd()}`);
    console.log(` Link: http://localhost:${PORT}\n`);
    console.log(`--- Activity Log ---`);
});