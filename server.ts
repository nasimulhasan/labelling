import express from "express";
import multer from "multer";
import * as XLSX from "xlsx";
import PDFDocument from "pdfkit";
import bwipjs from "bwip-js";
import { PDFDocument as PDFLibDocument } from "pdf-lib";
import archiver from "archiver";
import path from "path";
import fs from "fs";
import cors from "cors";
import { fileURLToPath } from "url";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const ASSETS_DIR = path.join(process.cwd(), "public", "assets");

const app = express();
export { app };
const PORT = 3000;

app.use(cors());
app.use(express.json({ limit: "100mb" }));
app.use(express.urlencoded({ limit: "100mb", extended: true }));

// Request logger for debugging
app.use((req, res, next) => {
  console.log(`${req.method} ${req.path}`);
  next();
});

const apiRouter = express.Router();

// Request logger for debugging
apiRouter.use((req, res, next) => {
  console.log(`API Request: ${req.method} ${req.path}`);
  next();
});

// Helper: Title Case
function titleCase(text: any): string {
  return String(text || "").trim().toLowerCase().replace(/\b\w/g, (c) => c.toUpperCase());
}

// Helper: Clean Phone
function cleanPhone(phone: any): string {
  let p = String(phone || "").replace(/\D/g, "");
  if (p && !p.startsWith("0")) p = "0" + p;
  return p;
}

interface LabelData {
  invoice: string;
  customerName: string;
  phone: string;
  address: string;
  totalAmount: string;
  totalItems: number;
  items: string[];
}

const upload = multer({ 
  storage: multer.memoryStorage(),
  limits: { fileSize: 100 * 1024 * 1024 } // 100MB limit
});

apiRouter.get("/health", (req, res) => {
  res.json({ 
    status: "ok", 
    env: process.env.NODE_ENV, 
    netlify: !!process.env.NETLIFY,
    cwd: process.cwd(),
    assetsDir: ASSETS_DIR,
    assetsExist: fs.existsSync(ASSETS_DIR),
    assetsContent: fs.existsSync(ASSETS_DIR) ? fs.readdirSync(ASSETS_DIR) : []
  });
});

apiRouter.post("/parse-excel", upload.single("file"), (req, res) => {
  if (!req.file) return res.status(400).json({ error: "No file uploaded" });

  try {
    const workbook = XLSX.read(req.file.buffer, { type: "buffer" });
    const sheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[sheetName];
    const data: any[] = XLSX.utils.sheet_to_json(worksheet, { defval: null });

    if (data.length === 0) return res.status(400).json({ error: "Excel file is empty" });

    const requiredCols = ["Invoice", "First Name", "Last Name", "Phone", "Address", "Order Total Amount"];
    const headers = Object.keys(data[0]);
    const missing = requiredCols.filter(c => !headers.includes(c));
    if (missing.length > 0) {
      return res.status(400).json({ error: `Missing required columns: ${missing.join(", ")}` });
    }

    // Forward fill and clean
    let lastValues: any = {};
    const processedData = data.map((row: any) => {
      requiredCols.forEach(col => {
        if (row[col] !== null && row[col] !== undefined && String(row[col]).trim() !== "") {
          lastValues[col] = row[col];
        } else {
          row[col] = lastValues[col];
        }
      });
      return row;
    });

    const invoices = Array.from(new Set(processedData.map((r: any) => String(r.Invoice).trim()))).filter(Boolean).sort() as string[];

    res.json({ invoices, data: processedData });
  } catch (err: any) {
    res.status(500).json({ error: err.message });
  }
});

apiRouter.post("/generate-labels", async (req, res) => {
  const { data, startInvoice, endInvoice } = req.body;

  if (!data || !startInvoice || !endInvoice) {
    return res.status(400).json({ error: "Missing parameters" });
  }

  try {
    const invoices = Array.from(new Set(data.map((r: any) => String(r.Invoice).trim()))).filter(Boolean).sort() as string[];
    const startIdx = invoices.indexOf(startInvoice);
    const endIdx = invoices.indexOf(endInvoice);

    if (startIdx === -1 || endIdx === -1) {
      return res.status(400).json({ error: "Invalid invoice range" });
    }

    const selectedInvoices = invoices.slice(startIdx, endIdx + 1);
    const filteredData = data.filter((r: any) => selectedInvoices.includes(String(r.Invoice).trim()));

    // Group by invoice
    const groups: Record<string, any[]> = {};
    filteredData.forEach((row: any) => {
      const inv = String(row.Invoice).trim();
      if (!groups[inv]) groups[inv] = [];
      groups[inv].push(row);
    });

    const labels: LabelData[] = [];
    for (const inv of selectedInvoices) {
      const group = groups[inv];
      if (!group) continue;

      let totalQty = 0;
      const validItems: string[] = [];
      let notesCombined = "";

      group.forEach((row: any) => {
        const itemName = row["Items"];
        const quantity = row["Quantity"];
        const note = row["NOTE"];

        if (itemName && String(itemName).trim() !== "") {
          const qty = parseInt(quantity) || 1;
          totalQty += qty;
          validItems.push(`${titleCase(itemName)} (${qty})`);
        }
        if (note) notesCombined += " " + String(note).toLowerCase();
      });

      if (validItems.length === 0) continue;

      const firstRow = group[0];
      const isPaid = notesCombined.includes("paid");
      const totalAmount = isPaid ? "0" : String(Math.floor(parseFloat(firstRow["Order Total Amount"]) || 0));

      labels.push({
        invoice: inv,
        customerName: titleCase(`${firstRow["First Name"]} ${firstRow["Last Name"]}`),
        phone: cleanPhone(firstRow["Phone"]),
        address: titleCase(firstRow["Address"]),
        totalAmount,
        totalItems: totalQty,
        items: validItems
      });
    }

    // Generate PDFs
    const archive = archiver("zip", { zlib: { level: 9 } });
    const buffers: { name: string; buffer: Buffer }[] = [];

    for (const label of labels) {
      const pdfBuffer = await generateLabelPDF(label);
      buffers.push({ name: `${label.invoice.replace(/[\/\\]/g, "-")}.pdf`, buffer: pdfBuffer });
    }

    // Merge all PDFs
    const mergedPdf = await PDFLibDocument.create();
    for (const { buffer } of buffers) {
      const doc = await PDFLibDocument.load(buffer);
      const copiedPages = await mergedPdf.copyPages(doc, doc.getPageIndices());
      copiedPages.forEach((page) => mergedPdf.addPage(page));
    }
    const mergedBuffer = Buffer.from(await mergedPdf.save());

    // Create ZIP
    res.attachment("shipping_labels.zip");
    archive.pipe(res);

    for (const { name, buffer } of buffers) {
      archive.append(buffer, { name });
    }
    archive.append(mergedBuffer, { name: "merged_labels.pdf" });

    await archive.finalize();

  } catch (err: any) {
    console.error(err);
    res.status(500).json({ error: err.message });
  }
});

apiRouter.use((req, res) => {
  res.status(404).json({ error: `API route not found: ${req.method} ${req.path}` });
});

// Mount the router at both /api and root to handle Netlify redirects and local dev
app.use("/api", apiRouter);
app.use("/", apiRouter);

// In dev, we might still need this if Vite doesn't handle it through the Express middleware
if (process.env.NODE_ENV !== "production") {
  app.use("/assets", express.static(ASSETS_DIR));
}

async function generateLabelPDF(label: LabelData): Promise<Buffer> {
  console.log(`Generating PDF for invoice: ${label.invoice}`);
  return new Promise(async (resolve, reject) => {
    try {
      const headerPath = path.join(ASSETS_DIR, "header.png");
      const footerPath = path.join(ASSETS_DIR, "footer.png");
      const fontPath = path.join(ASSETS_DIR, "Mango Dream.ttf");
      const bengaliFontPath = path.join(ASSETS_DIR, "Ruhul Amin Unicode.ttf");
      
      console.log(`Paths: header=${headerPath}, footer=${footerPath}, font=${fontPath}`);

      const headerBuffer = fs.existsSync(headerPath) ? fs.readFileSync(headerPath) : null;
      const footerBuffer = fs.existsSync(footerPath) ? fs.readFileSync(footerPath) : null;
      
      console.log(`Buffers: header=${!!headerBuffer}, footer=${!!footerBuffer}`);

      // 4x6 inches in points (72 points per inch)
      const doc = new PDFDocument({
        size: [288, 432],
        margins: { top: 15, bottom: 15, left: 15, right: 15 }
      });

      const fontName = "CustomFont";
      const bengaliFontName = "BengaliFont";
      
      if (fs.existsSync(fontPath)) {
        console.log("Registering CustomFont");
        doc.registerFont(fontName, fontPath);
      } else {
        console.warn("CustomFont path not found:", fontPath);
      }
      
      if (fs.existsSync(bengaliFontPath)) {
        console.log("Registering BengaliFont");
        doc.registerFont(bengaliFontName, bengaliFontPath);
      } else {
        console.warn("BengaliFont path not found:", bengaliFontPath);
      }

      const chunks: Buffer[] = [];
      doc.on("data", (chunk) => chunks.push(chunk));
      doc.on("end", () => resolve(Buffer.concat(chunks)));

      // Helper to detect Bengali text
      const hasBengali = (text: string) => /[\u0980-\u09FF]/.test(text);
      const getFont = (text: string) => {
        if (hasBengali(text) && fs.existsSync(bengaliFontPath)) return bengaliFontName;
        return fs.existsSync(fontPath) ? fontName : "Helvetica";
      };

      // Header Image
      if (headerBuffer) {
        doc.image(headerBuffer, 0, 0, { width: 288 });
      }

      // Barcode
      const barcodeData = `INV:${label.invoice} | Items:${label.totalItems} | Tk:${label.totalAmount}`;
      let barcodeBuffer: Buffer;
      try {
        barcodeBuffer = await bwipjs.toBuffer({
          bcid: "code128",
          text: barcodeData,
          scale: 2,
          height: 10,
          includetext: true,
          textxalign: "center",
        });
      } catch (barcodeErr) {
        console.error("Barcode generation failed:", barcodeErr);
        // Fallback or rethrow
        throw barcodeErr;
      }

      doc.image(barcodeBuffer, 44, 95, { width: 200 });

      // Content
      let y = 150;
      const labelWidth = 50;
      const valueX = 77;
      const lineHeight = 15;

      const defaultFont = fs.existsSync(fontPath) ? fontName : "Helvetica";
      doc.fontSize(10).font(defaultFont);

      const drawRow = (title: string, value: string, isMulti = false) => {
        const titleFont = getFont(title);
        const valueFont = getFont(value);

        doc.font(titleFont).text(title, 22, y, { width: labelWidth });
        doc.font(valueFont);
        
        if (isMulti) {
          doc.text(value, valueX, y, { width: 200 });
          y += doc.heightOfString(value, { width: 200 }) + 5;
        } else {
          doc.text(value, valueX, y);
          y += lineHeight;
        }
      };

      drawRow("Invoice #:", label.invoice);
      drawRow("Name:", label.customerName);
      drawRow("Phone:", label.phone);
      drawRow("Address:", label.address, true);
      drawRow("Total:", `Tk ${label.totalAmount}`);
      drawRow("Items:", String(label.totalItems));

      doc.font(getFont("Item Details:")).text("Item Details:", 22, y);
      y += 12;
      label.items.forEach(item => {
        const itemFont = getFont(item);
        doc.font(itemFont).text(`- ${item}`, 27, y, { width: 250 });
        y += doc.heightOfString(`- ${item}`, { width: 250 }) + 2;
      });

      // Footer Image
      if (footerBuffer) {
        doc.image(footerBuffer, 0, 300, { width: 288 });
      }

      doc.end();
    } catch (err) {
      reject(err);
    }
  });
}

async function startServer() {
  if (process.env.NODE_ENV !== "production") {
    const { createServer: createViteServer } = await import("vite");
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    app.use(express.static(path.join(__dirname, "dist")));
    app.get("*", (req, res) => {
      res.sendFile(path.join(__dirname, "dist", "index.html"));
    });
  }

  app.use((err: any, req: express.Request, res: express.Response, next: express.NextFunction) => {
    console.error(err);
    if (res.headersSent) return next(err);
    res.status(err.status || 500).json({
      error: err.message || "Internal Server Error",
    });
  });

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on http://localhost:${PORT}`);
  });
}

if (fileURLToPath(import.meta.url) === process.argv[1]) {
  startServer();
}
