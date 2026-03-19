const express = require("express");
const bodyParser = require("body-parser");
const ExcelJS = require("exceljs");
const fs = require("fs");
const cors = require("cors");
const path = require("path");

const app = express();

app.use(cors());
app.use(bodyParser.json());
app.use(bodyParser.urlencoded({ extended: true }));

const FILE_NAME = "registrations.xlsx";

// ✅ Serve HTML file
app.use(express.static(__dirname));

app.post("/submit", async (req, res) => {
  try {
    const data = req.body;

    let workbook = new ExcelJS.Workbook();
    let worksheet;

    if (fs.existsSync(FILE_NAME)) {
      await workbook.xlsx.readFile(FILE_NAME);
      worksheet = workbook.getWorksheet(1);
    } else {
      worksheet = workbook.addWorksheet("Registrations");

      worksheet.addRow([
        "Full Name","DOB","Age","Gender",
        "Guardian Name","Guardian Contact","Email","Phone",
        "Address","Dance Style","Batch","Timing","Level"
      ]);
    }

    worksheet.addRow([
      data.full_name || "",
      data.dob || "",
      data.age || "",
      data.gender || "",
      data.guardian_name || "",
      data.guardian_contact || "",
      data.guardian_email || "",
      data.primary_phone || "",
      data.address || "",
      Array.isArray(data.dance_style)
        ? data.dance_style.join(", ")
        : data.dance_style || "",
      Array.isArray(data.batch)
        ? data.batch.join(", ")
        : data.batch || "",
      data.timing || "",
      data.level || ""
    ]);

    await workbook.xlsx.writeFile(FILE_NAME);

    // ✅ Redirect to home after submit
    res.redirect("/index.html");

  } catch (error) {
    console.error(error);
    res.send("Error saving data");
  }
});

app.listen(3000, () => console.log("✅ Server running on http://localhost:3000"));