
const fileInput = document.getElementById("fileInput");
const cleanBtn = document.getElementById("cleanBtn");

const searchInput = document.getElementById("searchInput");
const columnFilter = document.getElementById("columnFilter");
const pageSize = document.getElementById("pageSize");

const prevBtn = document.getElementById("prevBtn");
const nextBtn = document.getElementById("nextBtn");
const resetBtn = document.getElementById("resetBtn");
const downloadBtn = document.getElementById("downloadBtn");
const downloadFormat = document.getElementById("downloadFormat");

let headers = [];
let cleanedData = [];
let filteredData = [];
let currentPage = 1;

pdfjsLib.GlobalWorkerOptions.workerSrc =
    "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";

// ===================================
// 1. UPLOAD AND READ FILE
// ===================================

cleanBtn.addEventListener("click", async () => {
    const file = fileInput.files[0];

    if (!file) {
        alert("Please upload a file.");
        return;
    }

    const extension = file.name.split(".").pop().toLowerCase();

    document.getElementById("message").textContent = "Processing file...";

    try {
        let rows = [];

        if (["csv", "xlsx", "xls"].includes(extension)) {
            rows = await readExcelOrCSV(file);
        } else if (extension === "json") {
            rows = await readJSON(file);
        } else if (extension === "txt") {
            rows = await readText(file);
        } else if (extension === "docx") {
            rows = await readWord(file);
        } else if (extension === "pdf") {
            rows = await readPDF(file);
        } else {
            throw new Error("Unsupported file format.");
        }

        if (!rows || rows.length < 1) {
            throw new Error("No readable data found.");
        }

        processData(rows);

        document.getElementById("fileName").textContent =
            "Uploaded File: " + file.name;

        document.getElementById("message").textContent =
            "Data cleaning completed successfully!";

    } catch (error) {
        console.error(error);
        document.getElementById("message").textContent =
            "Error: " + error.message;
    }
});

// ===================================
// 2. CSV AND EXCEL READER
// ===================================

async function readExcelOrCSV(file) {
    const buffer = await file.arrayBuffer();

    const workbook = XLSX.read(buffer, {
        type: "array",
        raw: false
    });

    const sheet = workbook.Sheets[workbook.SheetNames[0]];

    return XLSX.utils.sheet_to_json(sheet, {
        header: 1,
        defval: null,
        raw: false
    });
}

// ===================================
// 3. JSON READER
// ===================================

async function readJSON(file) {
    const text = await file.text();
    const json = JSON.parse(text);

    if (!Array.isArray(json)) {
        throw new Error("JSON must contain an array of records.");
    }

    if (json.length === 0) return [];

    if (json.every(item =>
        item !== null &&
        typeof item === "object" &&
        !Array.isArray(item)
    )) {
        const keys = [
            ...new Set(json.flatMap(item => Object.keys(item)))
        ];

        return [
            keys,
            ...json.map(item =>
                keys.map(key => item[key] ?? null)
            )
        ];
    }

    if (json.every(Array.isArray)) {
        return json;
    }

    return [
        ["Value"],
        ...json.map(value => [value])
    ];
}

// ===================================
// 4. TEXT FILE READER
// ===================================

async function readText(file) {
    const text = await file.text();
    return parseTextTable(text);
}

// ===================================
// 5. WORD DOCUMENT READER
// ===================================

async function readWord(file) {
    const buffer = await file.arrayBuffer();

    const result = await mammoth.extractRawText({
        arrayBuffer: buffer
    });

    return parseTextTable(result.value);
}

// ===================================
// 6. PDF READER
// ===================================

async function readPDF(file) {
    const buffer = await file.arrayBuffer();

    const pdf = await pdfjsLib.getDocument({
        data: new Uint8Array(buffer)
    }).promise;

    let allLines = [];

    for (let pageNumber = 1;
         pageNumber <= pdf.numPages;
         pageNumber++) {

        const page = await pdf.getPage(pageNumber);
        const content = await page.getTextContent();

        const items = content.items
            .filter(item => item.str.trim() !== "")
            .map(item => ({
                text: item.str,
                x: item.transform[4],
                y: item.transform[5]
            }))
            .sort((a, b) =>
                Math.abs(b.y - a.y) > 3
                    ? b.y - a.y
                    : a.x - b.x
            );

        let lines = [];

        items.forEach(item => {
            let line = lines.find(line =>
                Math.abs(line.y - item.y) <= 3
            );

            if (!line) {
                line = {
                    y: item.y,
                    items: []
                };
                lines.push(line);
            }

            line.items.push(item);
        });

        lines.sort((a, b) => b.y - a.y);

        lines.forEach(line => {
            line.items.sort((a, b) => a.x - b.x);

            const text = line.items
                .map(item => item.text)
                .join(" ");

            if (text.trim()) {
                allLines.push(text.trim());
            }
        });
    }

    if (allLines.length === 0) {
        throw new Error("No readable PDF text found.");
    }

    return parseTextTable(allLines.join("\n"));
}

// ===================================
// 7. CONVERT TEXT INTO TABLE
// ===================================

function parseTextTable(text) {
    const lines = text
        .split(/\r?\n/)
        .map(line => line.trim())
        .filter(line => line.length > 0);

    if (lines.length === 0) return [];

    const candidates = [",", "\t", "|", ";"];
    const firstLines = lines.slice(0, 10);

    let delimiter = "";
    let bestScore = 0;

    candidates.forEach(candidate => {
        const counts = firstLines.map(line =>
            line.split(candidate).length - 1
        );

        const score = counts.filter(count =>
            count > 0
        ).length;

        if (score > bestScore) {
            bestScore = score;
            delimiter = candidate;
        }
    });

    if (!delimiter) {
        const spaceSeparated = lines.map(line =>
            line.split(/\s{2,}/).length
        );

        if (spaceSeparated.some(count => count > 1)) {
            return lines.map(line =>
                line.split(/\s{2,}/).map(value => value.trim())
            );
        }

        return [
            ["Extracted Text"],
            ...lines.map(line => [line])
        ];
    }

    const workbook = XLSX.read(
        lines.join("\n"),
        { type: "string" }
    );

    const sheet = workbook.Sheets[workbook.SheetNames[0]];

    return XLSX.utils.sheet_to_json(sheet, {
        header: 1,
        defval: null,
        raw: false
    });
}

// ===================================
// 8. DATA CLEANING
// ===================================

function processData(rows) {
    headers = rows[0].map((value, index) =>
        String(value ?? `Column_${index + 1}`).trim()
    );

    const originalRows = rows.slice(1);

    let nullCount = 0;
    let duplicateCount = 0;
    let invalidCount = 0;

    const seen = new Set();
    cleanedData = [];

    originalRows.forEach(row => {
        const normalizedRow = headers.map((_, index) => {
            const value = row[index];

            return value === null || value === undefined
                ? ""
                : String(value).trim();
        });

        const hasNull = normalizedRow.some(value =>
            value === "" ||
            ["null", "undefined", "n/a", "na"].includes(
                value.toLowerCase()
            )
        );

        if (hasNull) {
            nullCount++;
            return;
        }

        const hasInvalid = normalizedRow.some(value =>
            /^(nan|infinity|-infinity)$/i.test(value)
        );

        if (hasInvalid) {
            invalidCount++;
            return;
        }

        const rowKey = JSON.stringify(normalizedRow);

        if (seen.has(rowKey)) {
            duplicateCount++;
            return;
        }

        seen.add(rowKey);
        cleanedData.push(normalizedRow);
    });

    document.getElementById("totalRows").textContent =
        originalRows.length;

    document.getElementById("nullCount").textContent =
        nullCount;

    document.getElementById("duplicateCount").textContent =
        duplicateCount;

    document.getElementById("invalidCount").textContent =
        invalidCount;

    document.getElementById("cleanRows").textContent =
        cleanedData.length;

    document.getElementById("report").classList.remove("hidden");
    document.getElementById("tableSection").classList.remove("hidden");

    columnFilter.innerHTML =
        '<option value="all">All Columns</option>';

    headers.forEach((header, index) => {
        const option = document.createElement("option");
        option.value = index;
        option.textContent = header;
        columnFilter.appendChild(option);
    });

    searchInput.value = "";
    columnFilter.value = "all";
    pageSize.value = "10";

    currentPage = 1;
    applyFilters();
}

// ===================================
// 9. SEARCH AND FILTER
// ===================================

function applyFilters() {
    const searchText = searchInput.value
        .toLowerCase()
        .trim();

    const selectedColumn = columnFilter.value;

    filteredData = cleanedData.filter(row => {
        if (selectedColumn === "all") {
            return row.some(value =>
                String(value).toLowerCase().includes(searchText)
            );
        }

        return String(row[Number(selectedColumn)])
            .toLowerCase()
            .includes(searchText);
    });

    currentPage = 1;
    displayTable();
}

// ===================================
// 10. DISPLAY TABLE
// ===================================

function displayTable() {
    const table = document.getElementById("dataTable");
    table.innerHTML = "";

    const size = Number(pageSize.value);

    const totalPages = Math.ceil(
        filteredData.length / size
    );

    const start = (currentPage - 1) * size;

    const pageData = filteredData.slice(
        start,
        start + size
    );

    const thead = document.createElement("thead");
    const headerRow = document.createElement("tr");

    headers.forEach(header => {
        const th = document.createElement("th");
        th.textContent = header;
        headerRow.appendChild(th);
    });

    thead.appendChild(headerRow);
    table.appendChild(thead);

    const tbody = document.createElement("tbody");

    pageData.forEach(row => {
        const tr = document.createElement("tr");

        row.forEach(value => {
            const td = document.createElement("td");
            td.textContent = value;
            tr.appendChild(td);
        });

        tbody.appendChild(tr);
    });

    if (pageData.length === 0) {
        const tr = document.createElement("tr");
        const td = document.createElement("td");

        td.colSpan = headers.length;
        td.textContent = "No matching data found.";

        tr.appendChild(td);
        tbody.appendChild(tr);
    }

    table.appendChild(tbody);

    document.getElementById("pageInfo").textContent =
        `Page ${totalPages === 0 ? 0 : currentPage} of ${totalPages}`;

    document.getElementById("resultCount").textContent =
        `Showing ${pageData.length} of ${filteredData.length} matching rows`;

    prevBtn.disabled = currentPage <= 1;

    nextBtn.disabled =
        currentPage >= totalPages || totalPages === 0;
}

// ===================================
// 11. SEARCH EVENTS
// ===================================

searchInput.addEventListener("input", applyFilters);
columnFilter.addEventListener("change", applyFilters);

pageSize.addEventListener("change", () => {
    currentPage = 1;
    displayTable();
});

// ===================================
// 12. PAGINATION
// ===================================

prevBtn.addEventListener("click", () => {
    if (currentPage > 1) {
        currentPage--;
        displayTable();
    }
});

nextBtn.addEventListener("click", () => {
    const totalPages = Math.ceil(
        filteredData.length / Number(pageSize.value)
    );

    if (currentPage < totalPages) {
        currentPage++;
        displayTable();
    }
});

// ===================================
// 13. RESET FILTERS
// ===================================

resetBtn.addEventListener("click", () => {
    searchInput.value = "";
    columnFilter.value = "all";
    pageSize.value = "10";
    applyFilters();
});

// ===================================
// 14. MULTI-FORMAT DOWNLOAD
// ===================================

downloadBtn.addEventListener("click", async () => {
    if (cleanedData.length === 0) {
        alert("No cleaned data available.");
        return;
    }

    const format = downloadFormat.value;
    const fileName = "cleaned_data";

    const jsonData = cleanedData.map(row => {
        const obj = {};

        headers.forEach((header, index) => {
            obj[header] = row[index] ?? "";
        });

        return obj;
    });

    try {

        // CSV
        if (format === "csv") {
            const worksheet = XLSX.utils.aoa_to_sheet([
                headers,
                ...cleanedData
            ]);

            const csv = XLSX.utils.sheet_to_csv(worksheet);

            downloadFile(
                "\uFEFF" + csv,
                fileName + ".csv",
                "text/csv;charset=utf-8;"
            );
        }

        // EXCEL
        else if (format === "xlsx") {
            const worksheet = XLSX.utils.aoa_to_sheet([
                headers,
                ...cleanedData
            ]);

            const workbook = XLSX.utils.book_new();

            XLSX.utils.book_append_sheet(
                workbook,
                worksheet,
                "Cleaned Data"
            );

            XLSX.writeFile(workbook, fileName + ".xlsx");
        }

        // JSON
        else if (format === "json") {
            downloadFile(
                JSON.stringify(jsonData, null, 4),
                fileName + ".json",
                "application/json;charset=utf-8;"
            );
        }

        // TXT
        else if (format === "txt") {
            const textData = [
                headers.join("\t"),
                ...cleanedData.map(row => row.join("\t"))
            ].join("\n");

            downloadFile(
                textData,
                fileName + ".txt",
                "text/plain;charset=utf-8;"
            );
        }

        // PDF
        else if (format === "pdf") {
            if (!window.jspdf || !window.jspdf.jsPDF) {
                throw new Error("PDF export library did not load.");
            }

            const { jsPDF } = window.jspdf;
            const pdf = new jsPDF({ orientation: "landscape" });

            pdf.text("Cleaned Dataset", 14, 15);

            pdf.autoTable({
                head: [headers],
                body: cleanedData,
                startY: 22,
                theme: "grid",
                styles: {
                    fontSize: 8,
                    cellPadding: 2
                },
                headStyles: {
                    fontStyle: "bold"
                }
            });

            pdf.save(fileName + ".pdf");
        }

        // WORD DOCX
        else if (format === "docx") {
            if (!window.docx) {
                throw new Error("Word export library did not load.");
            }

            const {
                Document,
                Packer,
                Paragraph,
                HeadingLevel
            } = window.docx;

            const paragraphs = [
                new Paragraph({
                    text: "Cleaned Dataset",
                    heading: HeadingLevel.HEADING_1
                }),

                new Paragraph(headers.join(" | "))
            ];

            cleanedData.forEach(row => {
                paragraphs.push(
                    new Paragraph(row.join(" | "))
                );
            });

            const doc = new Document({
                sections: [{
                    children: paragraphs
                }]
            });

            const blob = await Packer.toBlob(doc);

            downloadBlob(blob, fileName + ".docx");
        }

        else {
            alert("Unsupported download format.");
        }

    } catch (error) {
        console.error(error);
        alert("Download failed: " + error.message);
    }
});

// ===================================
// 15. DOWNLOAD HELPERS
// ===================================

function downloadFile(content, fileName, mimeType) {
    const blob = new Blob(
        [content],
        { type: mimeType }
    );

    downloadBlob(blob, fileName);
}

function downloadBlob(blob, fileName) {
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");

    link.href = url;
    link.download = fileName;

    document.body.appendChild(link);
    link.click();
    link.remove();

    setTimeout(() => {
        URL.revokeObjectURL(url);
    }, 1000);
}
