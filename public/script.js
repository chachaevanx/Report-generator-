const form = document.querySelector("form");

const generateButton = document.getElementById("generateButton");
const loadingMessage = document.getElementById("loadingMessage");
const errorMessage = document.getElementById("errorMessage");
const reportSection = document.getElementById("reportSection");
const reportPreview = document.getElementById("reportPreview");

const downloadWord = document.getElementById("downloadWord");
const downloadPDF = document.getElementById("downloadPDF");

let currentReportId = null;

function escapeHTML(value) {
  return String(value).replace(/[&<>"']/g, character => ({
    "&": "&amp;",
    "<": "&lt;",
    ">": "&gt;",
    '"': "&quot;",
    "'": "&#039;"
  })[character]);
}

function renderReport(text) {
  const safe = escapeHTML(text);

  return safe
    .replace(/^### (.*)$/gm, "<h3>$1</h3>")
    .replace(/^## (.*)$/gm, "<h2>$1</h2>")
    .replace(/^# (.*)$/gm, "<h1>$1</h1>")
    .replace(/^\- (.*)$/gm, "<li>$1</li>")
    .replace(/\*\*(.*?)\*\*/g, "<strong>$1</strong>")
    .replace(/\n\n/g, "</p><p>")
    .replace(/\n/g, "<br>");
}

function showError(message) {
  errorMessage.textContent = message;
  errorMessage.hidden = false;
}

form.addEventListener("submit", async event => {
  event.preventDefault();

  errorMessage.hidden = true;
  reportSection.hidden = true;
  loadingMessage.hidden = false;
  generateButton.disabled = true;
  generateButton.textContent = "Generating report...";

  try {
    const formData = new FormData(form);

    const response = await fetch("/api/reports/generate", {
      method: "POST",
      body: formData
    });

    const result = await response.json();

    if (!response.ok) {
      throw new Error(result.error || "Report generation failed.");
    }

    currentReportId = result.reportId;
    reportPreview.innerHTML = "<p>" +
      renderReport(result.report) + "</p>";

    reportSection.hidden = false;
    reportSection.scrollIntoView({ behavior: "smooth" });

  } catch (error) {
    showError(error.message || "Something went wrong. Please try again.");
  } finally {
    loadingMessage.hidden = true;
    generateButton.disabled = false;
    generateButton.textContent = "Generate Laboratory Report";
  }
});

async function downloadReport(format) {
  if (!currentReportId) {
    showError("Generate a report before downloading.");
    return;
  }

  try {
    const response = await fetch(
      `/api/reports/${currentReportId}/${format}`
    );

    if (!response.ok) {
      const result = await response.json().catch(() => ({}));
      throw new Error(result.error || "Download failed.");
    }

    const blob = await response.blob();
    const url = URL.createObjectURL(blob);

    const link = document.createElement("a");
    link.href = url;
    link.download = `laboratory-report.${format}`;
    document.body.appendChild(link);
    link.click();
    link.remove();

    URL.revokeObjectURL(url);

  } catch (error) {
    showError(error.message);
  }
}

downloadWord.addEventListener("click", () => downloadReport("docx"));
downloadPDF.addEventListener("click", () => downloadReport("pdf"));
    
