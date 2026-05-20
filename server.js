const express = require("express");
const multer = require("multer");
const XLSX = require("xlsx");
const ExcelJS = require("exceljs");
const fs = require("fs");
const archiver = require("archiver");
const cors = require("cors");
const { PDFDocument } = require("pdf-lib");

const app = express();
app.use(cors());

const upload = multer({ dest: "uploads/" });

app.use(express.static("public"));

function obtenerPeriodo(nombre) {
    const match = nombre.match(/\d{2}-\d{4}/);
    return match ? match[0] : null;
}

app.post("/procesar", upload.fields([
    { name: "lista", maxCount: 1 },
    { name: "archivos", maxCount: 50 }
]), async (req, res) => {

    const lista = req.files["lista"][0];
    const archivos = req.files["archivos"];

    const workbook = XLSX.readFile(lista.path);
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const data = XLSX.utils.sheet_to_json(sheet);

    let errores = [];

    if (!fs.existsSync("salida")) fs.mkdirSync("salida");

    for (let file of archivos) {

        let encontrado = false;

        for (let row of data) {
            const tipo = row.tipo.toLowerCase();
            const unidad = row.unidad.toLowerCase();
            const password = row.password;

            const nombre = file.originalname.toLowerCase();

            if (nombre.includes(tipo) && nombre.includes(unidad)) {

                try {

                    if (nombre.endsWith(".xlsx")) {
                        const wb = new ExcelJS.Workbook();
                        await wb.xlsx.readFile(file.path);

                        await wb.xlsx.writeFile(`salida/${file.originalname}`, {
                            password: password
                        });

                    } else if (nombre.endsWith(".pdf")) {

                        const pdfBytes = fs.readFileSync(file.path);
                        const pdfDoc = await PDFDocument.load(pdfBytes);

                        pdfDoc.encrypt({
                            userPassword: password,
                            ownerPassword: password
                        });

                        const finalPdf = await pdfDoc.save();
                        fs.writeFileSync(`salida/${file.originalname}`, finalPdf);
                    }

                    encontrado = true;

                } catch (e) {
                    errores.push(`Error en ${file.originalname}`);
                }
            }
        }

        if (!encontrado) {
            errores.push(`No se encontró coincidencia para ${file.originalname}`);
        }
    }

    res.setHeader("Content-Type", "application/zip");
    res.setHeader("Content-Disposition", "attachment; filename=resultado.zip");

    const archive = archiver("zip");
    archive.pipe(res);

    fs.readdirSync("salida").forEach(file => {
        archive.file(`salida/${file}`, { name: file });
    });

    archive.finalize();
});

const PORT = process.env.PORT || 3000;

app.listen(PORT, () => {
    console.log("Servidor corriendo en puerto " + PORT);
});