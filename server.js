const express = require("express");
const multer = require("multer");
const XLSX = require("xlsx");
const PDFDocument = require("pdfkit");
const cors = require("cors");

const app = express();
app.use(cors());

const upload = multer({ storage: multer.memoryStorage() });

app.post("/excel-to-pdf", upload.single("file"), (req, res) => {
    const workbook = XLSX.read(req.file.buffer, { type: "buffer" });
    const doc = new PDFDocument({ size: "A4", layout: "landscape", margin: 30 });

    res.setHeader("Content-Type", "application/pdf");
    res.setHeader("Content-Disposition", "attachment; filename=hasil-excel.pdf");

    doc.pipe(res);

    workbook.SheetNames.forEach((sheetName, index) => {
        if (index > 0) doc.addPage();

        const sheet = workbook.Sheets[sheetName];
        const data = XLSX.utils.sheet_to_json(sheet, { header: 1 });

        doc.fontSize(14).text(`Sheet: ${sheetName}`, { align: "center" });
        doc.moveDown();

        const startX = 30;
        let startY = doc.y;
        const rowHeight = 20;
        const colWidth = 100;

        data.forEach((row) => {
            let x = startX;
            row.forEach((cell) => {
                doc.rect(x, startY, colWidth, rowHeight).stroke();
                doc.fontSize(8).text(cell ? String(cell) : "", x + 5, startY + 5, {
                    width: colWidth - 10
                });
                x += colWidth;
            });
            startY += rowHeight;

            if (startY > doc.page.height - 50) {
                doc.addPage();
                startY = 50;
            }
        });
    });

    doc.end();
});

app.listen(3000, () => {
    console.log("Server running on http://localhost:3000");
});

