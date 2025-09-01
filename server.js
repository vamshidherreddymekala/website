const express = require("express");
const path = require("path");
const ExcelJS = require("exceljs");

const app = express();
app.use(express.json());

// Serve static files (HTML, CSS, JS) from public folder
app.use(express.static(path.join(__dirname, "public")));

const filePath = path.join(__dirname, "expenses.xlsx");
const workbook = new ExcelJS.Workbook();
let sheet;

// Initialize Excel sheet
(async () => {
  try {
    await workbook.xlsx.readFile(filePath);
    sheet = workbook.getWorksheet("Expenses");
  } catch {
    sheet = workbook.addWorksheet("Expenses");
    sheet.addRow(["Date", "Category", "Amount", "Note"]);
    await workbook.xlsx.writeFile(filePath);
  }
})();

// API to add expense
app.post("/add-expense", async (req, res) => {
  const { date, category, amount, note } = req.body;
  sheet.addRow([date, category, amount, note]);
  await workbook.xlsx.writeFile(filePath);
  res.json({ message: "Expense added successfully!" });
});

// API to download Excel
app.get("/download-excel", (req, res) => {
  res.download(filePath);
});

// Route to serve frontend
app.get("/", (req, res) => {
  res.sendFile(path.join(__dirname, "public", "index.html"));
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () =>
  console.log(`🚀 Server running on http://localhost:${PORT}`)
);
