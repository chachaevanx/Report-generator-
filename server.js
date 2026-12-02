require("dotenv").config();

const express = require("express");
const multer = require("multer");
const OpenAI = require("openai");
const { Pool } = require("pg");
const mammoth = require("mammoth");
const XLSX = require("xlsx");
const PDFDocument = require("pdfkit");
const {
  Document,
  Paragraph,
  HeadingLevel,
  Packer
} = require("docx");
const { toFile } = require("openai/uploads");
const path = require("path");
const crypto = require("crypto");

const app = express();
const PORT = process.env.PORT || 3000;

app.use(express.json({ limit: "2mb" }));
app.use(express.urlencoded({ extended: true }));

// --------------------------------------------------
// CONFIGURATION
// --------------------------------------------------

if (!process.env.OPENAI_API_KEY) {
  console.error("Missing OPENAI_API_KEY environment variable.");
  process.exit(1);
}

if (!process.env.DATABASE_URL) {
  console.error("Missing DATABASE_URL environment variable.");
  process.exit(1);
}

const openai = new OpenAI({
  apiKey: process.env.OPENAI_API_KEY
});

const MODEL = process.env.OPENAI_MODEL || "gpt-6.2-sol";

const pool = new Pool({
  connectionString: process.env.DATABASE_URL,
  ssl: process.env.DATABASE_URL.includes("localhost")
    ? false
    : { rejectUnauthorized: false }
});

// --------------------------------------------------
// DATABASE
// --------------------------------------------------

async function initializeDatabase() {
  await pool.query(`
    CREATE TABLE IF NOT EXISTS lab_reports (
      id UUID PRIMARY KEY,
      student_name TEXT NOT NULL,
      registration_number TEXT NOT NULL,
      institution TEXT NOT NULL,
      department TEXT NOT NULL,
      course TEXT NOT NULL,
      academic_level TEXT NOT NULL,
      report_title TEXT NOT NULL,
      subject TEXT NOT NULL,
      experiment_date DATE,
      submission_date DATE,
      instructions TEXT,
      report_content TEXT NOT NULL,
      status TEXT DEFAULT 'completed',
      created_at TIMESTAMPTZ DEFAULT NOW()
    );
  `);

  console.log("Database initialized.");
}

// --------------------------------------------------
// FILE UPLOAD
// --------------------------------------------------

const storage = multer.memoryStorage();

const upload = multer({
  storage,
  limits: {
    fileSize: 15 * 1024 * 1024,
    files: 12
  }
});

const uploadFields = upload.fields([
  { name: "manual", maxCount: 1 },
  { name: "supportingDocuments", maxCount: 8 },
  { name: "labData", maxCount: 1 }
]);

const ALLOWED_EXTENSIONS = new Set([
  ".pdf", ".doc", ".docx", ".txt",
  ".xls", ".xlsx", ".csv",
  ".jpg", ".jpeg", ".png"
]);

function validateFiles(files) {
  for (const group of Object.values(files || {})) {
    for (const file of group) {
      const extension = path.extname(file.originalname).toLowerCase();

      if (!ALLOWED_EXTENSIONS.has(extension)) {
        throw new Error(
          `Unsupported file type: ${file.originalname}`
        );
      }
    }
  }
}

function getExtension(file) {
  return path.extname(file.originalname).toLowerCase();
}

// --------------------------------------------------
// EXTRACT TEXT FROM DOCUMENTS
// --------------------------------------------------

async function extractDocument(file) {
  const extension = getExtension(file);

  if (extension === ".txt" || extension === ".csv") {
    return file.buffer.toString("utf8");
  }

  if (extension === ".docx") {
    const result = await mammoth.extractRawText({
      buffer: file.buffer
    });

    return result.value;
  }

  if (extension === ".xls" || extension === ".xlsx") {
    const workbook = XLSX.read(file.buffer, {
      type: "buffer"
    });

    return workbook.SheetNames.map(sheetName => {
      const sheet = workbook.Sheets[sheetName];

      return (
        "SHEET: " + sheetName + "\n" +
        XLSX.utils.sheet_to_csv(sheet)
      );
    }).join("\n\n");
  }

  if (extension === ".doc") {
    throw new Error(
      "Old .doc files are not supported yet. Save this document as .docx or PDF and upload again."
    );
  }

  return null;
}

// --------------------------------------------------
// ADD FILES TO AI INPUT
// --------------------------------------------------

async function addFileToAI(file, label, content) {
  const extension = getExtension(file);

  if (
    extension === ".txt" ||
    extension === ".csv" ||
    extension === ".docx" ||
    extension === ".xls" ||
    extension === ".xlsx"
  ) {
    const extracted = await extractDocument(file);

    return {
      type: "input_text",
      text:
        `\n\nDOCUMENT: ${label} - ${file.originalname}\n` +
        (extracted || "No readable text was extracted.")
    };
  }

  if (extension === ".jpg" ||
      extension === ".jpeg" ||
      extension === ".png") {

    const mime = extension === ".png"
      ? "image/png"
      : "image/jpeg";

    return {
      type: "input_image",
      image_url:
        `data:${mime};base64,${file.buffer.toString("base64")}`,
      detail: "high"
    };
  }

  if (extension === ".pdf") {
    const uploadedFile = await openai.files.create({
      file: await toFile(
        file.buffer,
        file.originalname,
        { type: "application/pdf" }
      ),
      purpose: "user_data"
    });

    return {
      type: "input_file",
      file_id: uploadedFile.id
    };
  }

  throw new Error(
    `Cannot process ${file.originalname}`
  );
}

// --------------------------------------------------
// REPORT GENERATION
// --------------------------------------------------

function buildInstructions(body) {
  return `
You are Chacha AI, a professional scientific and engineering
laboratory report writing assistant.

Your task is to prepare a formal laboratory report using
the student's uploaded practical manual, supporting documents,
lecturer instructions and experimental data.

STUDENT DETAILS
Name: ${body.studentName}
Registration number: ${body.regNumber}
Institution: ${body.institution}
Department: ${body.department}
Course: ${body.course}
Academic level: ${body.academicLevel}

EXPERIMENT DETAILS
Title: ${body.reportTitle}
Subject: ${body.subject}
Experiment date: ${body.experimentDate}
Submission date: ${body.submissionDate || "Not supplied"}

ADDITIONAL INSTRUCTIONS
${body.instructions || "No additional instructions supplied."}

STRICT ACADEMIC ACCURACY RULES:

1. Follow the uploaded practical manual and its terminology.
2. Use only experimental readings and observations supplied by
   the student.
3. NEVER invent measurements, experimental results, apparatus,
   procedures, observations or references.
4. Do not pretend that an experiment was performed if the
   supplied material does not establish that.
5. If data is missing, identify it clearly.
6. Do not fabricate calculations. Show formulas and calculate
   only when the necessary values are available.
7. Distinguish measured values, calculated values and theoretical
   values.
8. Identify inconsistencies or unreadable data.
9. Do not invent citations or sources.
10. Write in formal scientific and engineering reporting language.
11. Use SI units where applicable.
12. Follow the lecturer's instructions where they do not conflict
    with the accuracy requirements above.

REPORT STRUCTURE:

TITLE PAGE
ABSTRACT
1. INTRODUCTION
2. OBJECTIVES
3. THEORETICAL BACKGROUND
4. APPARATUS AND MATERIALS
5. EXPERIMENTAL PROCEDURE
6. EXPERIMENTAL DATA AND RESULTS
7. CALCULATIONS AND DATA ANALYSIS
8. DISCUSSION
9. SOURCES OF ERROR AND PRECAUTIONS
10. CONCLUSION
11. REFERENCES

Adapt sections to the actual experiment and the supplied manual.
Do not add unsupported content merely to fill a section.

Use clear Markdown headings and tables where appropriate.

At the end, include a section called:
"INFORMATION REQUIRING STUDENT VERIFICATION"

List any missing, unclear or conflicting information there.

Return the complete report only.
`;
}

app.post(
  "/api/reports/generate",
  uploadFields,
  async (req, res) => {

    try {
      const body = req.body;

      const required = [
        "studentName",
        "regNumber",
        "institution",
        "department",
        "course",
        "academicLevel",
        "reportTitle",
        "subject",
        "experimentDate"
      ];

      for (const field of required) {
        if (!body[field] || !String(body[field]).trim()) {
          return res.status(400).json({
            error: `Missing required field: ${field}`
          });
        }
      }

      const manual = req.files?.manual?.[0];
      const labData = req.files?.labData?.[0];

      if (!manual || !labData) {
        return res.status(400).json({
          error: "Upload both the practical manual and experimental data."
        });
      }

      validateFiles(req.files);

      const content = [
        {
          type: "input_text",
          text: buildInstructions(body)
        }
      ];

      content.push(
        await addFileToAI(
          manual,
          "PRACTICAL MANUAL",
          content
        )
      );

      for (const file of req.files?.supportingDocuments || []) {
        content.push(
          await addFileToAI(
            file,
            "SUPPORTING DOCUMENT",
            content
          )
        );
      }

      content.push(
        await addFileToAI(
          labData,
          "EXPERIMENTAL DATA",
          content
        )
      );

      const response = await openai.responses.create({
        model: MODEL,
        input: [
          {
            role: "user",
            content
          }
        ],
        max_output_tokens: 10000
      });

      const report = response.output_text;

      if (!report || !report.trim()) {
        throw new Error(
          "The AI did not return a report. Please try again."
        );
      }

      const id = crypto.randomUUID();

      await pool.query(
        `INSERT INTO lab_reports (
          id,
          student_name,
          registration_number,
          institution,
          department,
          course,
          academic_level,
          report_title,
          subject,
          experiment_date,
          submission_date,
          instructions,
          report_content
        ) VALUES (
          $1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11,$12,$13
        )`,
        [
          id,
          body.studentName,
          body.regNumber,
          body.institution,
          body.department,
          body.course,
          body.academicLevel,
          body.reportTitle,
          body.subject,
          body.experimentDate || null,
          body.submissionDate || null,
          body.instructions || "",
          report
        ]
      );

      res.json({
        success: true,
        reportId: id,
        report
      });

    } catch (error) {
      console.error("Report generation error:", error);

      res.status(500).json({
        error: error.message || "Report generation failed."
      });
    }
  }
);

// --------------------------------------------------
// GET A SAVED REPORT
// --------------------------------------------------

app.get("/api/reports/:id", async (req, res) => {
  try {
    const result = await pool.query(
      "SELECT * FROM lab_reports WHERE id = $1",
      [req.params.id]
    );

    if (!result.rows.length) {
      return res.status(404).json({
        error: "Report not found."
      });
    }

    res.json(result.rows[0]);

  } catch (error) {
    console.error(error);

    res.status(500).json({
      error: "Could not retrieve report."
    });
  }
});

// --------------------------------------------------
// REPORT TEXT TO WORD PARAGRAPHS
// --------------------------------------------------

function makeWordParagraphs(text) {
  return String(text).split("\n").map(line => {
    const trimmed = line.trim();

    if (trimmed.startsWith("# ")) {
      return new Paragraph({
        text: trimmed.slice(2),
        heading: HeadingLevel.HEADING_1
      });
    }

    if (trimmed.startsWith("## ")) {
      return new Paragraph({
        text: trimmed.slice(3),
        heading: HeadingLevel.HEADING_2
      });
    }

    if (trimmed.startsWith("### ")) {
      return new Paragraph({
        text: trimmed.slice(4),
        heading: HeadingLevel.HEADING_3
      });
    }

    return new Paragraph({
      text: trimmed.replace(/^[-*]\s+/, ""),
      spacing: { after: 120 }
    });
  });
}

// --------------------------------------------------
// DOWNLOAD WORD
// --------------------------------------------------

app.get("/api/reports/:id/docx", async (req, res) => {
  try {
    const result = await pool.query(
      "SELECT * FROM lab_reports WHERE id = $1",
      [req.params.id]
    );

    if (!result.rows.length) {
      return res.status(404).json({
        error: "Report not found."
      });
    }

    const report = result.rows[0];

    const doc = new Document({
      sections: [{
        properties: {},
        children: [
          new Paragraph({
            text: report.institution,
            heading: HeadingLevel.HEADING_1
          }),
          new Paragraph({
            text: report.report_title,
            heading: HeadingLevel.TITLE
          }),
          new Paragraph(`Student: ${report.student_name}`),
          new Paragraph(`Registration Number: ${report.registration_number}`),
          new Paragraph(`Department: ${report.department}`),
          new Paragraph(`Course: ${report.course}`),
          new Paragraph(" "),
          ...makeWordParagraphs(report.report_content)
        ]
      }]
    });

    const buffer = await Packer.toBuffer(doc);

    res.setHeader(
      "Content-Type",
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    );

    res.setHeader(
      "Content-Disposition",
      'attachment; filename="laboratory-report.docx"'
    );

    res.send(buffer);

  } catch (error) {
    console.error(error);

    res.status(500).json({
      error: "Word document generation failed."
    });
  }
});

// --------------------------------------------------
// DOWNLOAD PDF
// --------------------------------------------------

app.get("/api/reports/:id/pdf", async (req, res) => {
  try {
    const result = await pool.query(
      "SELECT * FROM lab_reports WHERE id = $1",
      [req.params.id]
    );

    if (!result.rows.length) {
      return res.status(404).json({
        error: "Report not found."
      });
    }

    const report = result.rows[0];

    res.setHeader("Content-Type", "application/pdf");
    res.setHeader(
      "Content-Disposition",
      'attachment; filename="laboratory-report.pdf"'
    );

    const pdf = new PDFDocument({
      size: "A4",
      margins: {
        top: 60,
        bottom: 60,
        left: 60,
        right: 60
      }
    });

    pdf.pipe(res);

    pdf.fontSize(18).font("Helvetica-Bold")
      .text(report.institution, { align: "center" });

    pdf.moveDown();
    pdf.fontSize(16).text(report.report_title, {
      align: "center"
    });

    pdf.moveDown();

    pdf.fontSize(11).font("Helvetica")
      .text(`Student: ${report.student_name}`);

    pdf.text(`Registration Number: ${report.registration_number}`);
    pdf.text(`Department: ${report.department}`);
    pdf.text(`Course: ${report.course}`);

    pdf.moveDown(2);

    const lines = report.report_content.split("\n");

    for (const line of lines) {
      const trimmed = line.trim();

      if (!trimmed) {
        pdf.moveDown(0.5);
        continue;
      }

      if (trimmed.startsWith("#")) {
        pdf.moveDown();
        pdf.font("Helvetica-Bold")
          .fontSize(trimmed.startsWith("## ") ? 13 : 15)
          .text(trimmed.replace(/^#+\s*/, ""));
        pdf.moveDown(0.4);
      } else {
        pdf.font("Helvetica")
          .fontSize(10)
          .text(trimmed, {
            lineGap: 3,
            paragraphGap: 5
          });
      }
    }

    pdf.end();

  } catch (error) {
    console.error(error);

    if (!res.headersSent) {
      res.status(500).json({
        error: "PDF generation failed."
      });
    }
  }
});

// --------------------------------------------------
// HEALTH CHECK
// --------------------------------------------------

app.get("/api/health", async (req, res) => {
  try {
    await pool.query("SELECT 1");

    res.json({
      status: "online",
      database: "connected",
      service: "Chacha AI Lab Report Generator"
    });

  } catch (error) {
    res.status(503).json({
      status: "error",
      database: "disconnected"
    });
  }
});

// --------------------------------------------------
// FRONTEND
// --------------------------------------------------

app.use(express.static(path.join(__dirname, "public")));

app.get("/", (req, res) => {
  res.sendFile(path.join(__dirname, "public", "index.html"));
});

// --------------------------------------------------
// START SERVER
// --------------------------------------------------

initializeDatabase()
  .then(() => {
    app.listen(PORT, () => {
      console.log(
        `Chacha AI server running on port ${PORT}`
      );
    });
  })
  .catch(error => {
    console.error("Database initialization failed:", error);
    process.exit(1);
  });
        
