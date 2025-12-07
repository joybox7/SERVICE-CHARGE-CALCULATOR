let latestQuotas = null;
let latestTotals = null;

document.getElementById("excelFile").addEventListener("change", handleFile);
const downloadBtn = document.getElementById("downloadPdfBtn");

if (downloadBtn) {
    downloadBtn.addEventListener("click", downloadPdfSummary);
}

function handleFile(e) {
    const file = e.target.files[0];

    // Show file name in UI
    const fileNameSpan = document.getElementById("fileName");
    if (fileNameSpan) {
        fileNameSpan.textContent = file ? file.name : "No file selected";
    }

    if (!file) return;

    const reader = new FileReader();

    reader.onload = function (event) {
        const data = new Uint8Array(event.target.result);
        const workbook = XLSX.read(data, { type: "array" });

        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(sheet);

        processData(rows);
    };

    reader.readAsArrayBuffer(file);
}

/* -------------------------
   CLIENT TYPE DETECTION
-------------------------- */
function getClientType(name = "") {
    name = name.toLowerCase().trim();

    if (name.startsWith("ytsk")) return "YTSK";
    if (name.includes("bapa nagar")) return "YTSK";
    if (name.startsWith("misc")) return "MISC";
    if (name.startsWith("counter")) return "COUNTER";

    return "OTHER";
}

/* -------------------------
   QUOTA DETECTION
-------------------------- */
function getQuota(trainNo = "") {
    trainNo = String(trainNo).trim().toUpperCase();

    if (trainNo.startsWith("T") || trainNo.endsWith("T"))
        return "TAKTAL";

    return "OTHER";
}

/* -------------------------
   FORMAT NUMBER (INDIAN)
-------------------------- */
function format(num) {
    return Number(num).toLocaleString("en-IN");
}

/* -------------------------
   MAIN PROCESSING
-------------------------- */
function processData(rows) {
    const quotas = {
        TAKTAL: initTotals(),
        OTHER: initTotals()
    };

    rows.forEach(r => {
        const quota = getQuota(r.TRAIN_NO);
        const client = getClientType(r.PartyName);

        const svc = Number(r.ServCharge) || 0;
        const misc = Number(r.MiscCharge) || 0;
        const stn = Number(r.StBoyCom) || 0;

        quotas[quota][client].service += svc;
        quotas[quota][client].misc += misc;
        quotas[quota][client].station += stn;
        quotas[quota][client].net += (svc + misc - stn);
        quotas[quota][client].rows++;
    });

    const totals = {
        TAKTAL: calculateTotals(quotas.TAKTAL),
        OTHER: calculateTotals(quotas.OTHER)
    };

    latestQuotas = quotas;
    latestTotals = totals;

    renderSummary(totals);
    renderTables(quotas);

    // Enable PDF button
    if (downloadBtn) {
        downloadBtn.disabled = false;
        downloadBtn.classList.remove("btn--disabled");
    }
}

function initTotals() {
    return {
        COUNTER: { service: 0, misc: 0, station: 0, net: 0, rows: 0 },
        YTSK: { service: 0, misc: 0, station: 0, net: 0, rows: 0 },
        MISC: { service: 0, misc: 0, station: 0, net: 0, rows: 0 },
        OTHER: { service: 0, misc: 0, station: 0, net: 0, rows: 0 }
    };
}

/* -------------------------
   CALCULATE TOTALS PER QUOTA
-------------------------- */
function calculateTotals(quotaData) {
    const total = { service: 0, misc: 0, station: 0, net: 0, rows: 0 };
    for (const type of ["COUNTER", "YTSK", "MISC", "OTHER"]) {
        const x = quotaData[type];
        total.service += x.service;
        total.misc += x.misc;
        total.station += x.station;
        total.net += x.net;
        total.rows += x.rows;
    }
    return total;
}

/* -------------------------
   SUMMARY CARD (UI)
-------------------------- */
function renderSummary(totals) {
    const summaryDiv = document.getElementById("summary");
    if (!summaryDiv || !totals.TAKTAL || !totals.OTHER) return;

    const grandNet = (totals.TAKTAL.net || 0) + (totals.OTHER.net || 0);

    summaryDiv.innerHTML = `
        <div class="summary-card">
            <h3>Day Summary</h3>
            <div class="summary-grid">
                <div class="summary-item">
                    <div class="label">Tatkal Quota Total Profit</div>
                    <div class="value">₹ ${format(totals.TAKTAL.net.toFixed(2))}</div>
                    <div class="sub">Tickets: ${format(totals.TAKTAL.rows)}</div>
                </div>

                <div class="summary-item">
                    <div class="label">Other Quota Total Profit</div>
                    <div class="value">₹ ${format(totals.OTHER.net.toFixed(2))}</div>
                    <div class="sub">Tickets: ${format(totals.OTHER.rows)}</div>
                </div>

                <div class="summary-item summary-item--highlight">
                    <div class="label">Grand Total Profit</div>
                    <div class="value">₹ ${format(grandNet.toFixed(2))}</div>
                    <div class="sub">All quotas combined</div>
                </div>
            </div>
        </div>
    `;
}

/* -------------------------
   RENDER HTML TABLES
-------------------------- */
function renderTables(quotas) {
    const container = document.getElementById("tables");
    container.innerHTML = "";

    Object.keys(quotas).forEach(quotaName => {
        container.innerHTML += `
            <div class="section-title">${quotaName} QUOTA</div>
            ${renderTable(quotas[quotaName])}
        `;
    });
}

function renderTable(data) {
    let html = `
    <div class="table-wrapper">
    <table>
        <tr>
            <th>Client Type</th>
            <th>Service Charge (+)</th>
            <th>Misc Charge (+)</th>
            <th>Station Boy (-)</th>
            <th>Total Profit (Net)</th>
            <th>Rows</th>
        </tr>
    `;

    for (const type of ["COUNTER", "YTSK", "MISC", "OTHER"]) {
        const x = data[type];
        html += `
            <tr>
                <td>${type}</td>
                <td>${format(x.service)}</td>
                <td>${format(x.misc)}</td>
                <td>${format(x.station)}</td>
                <td>${format(x.net)}</td>
                <td>${x.rows}</td>
            </tr>
        `;
    }

    const total = calculateTotals(data);

    html += `
        <tr class="total-row">
            <td>TOTAL</td>
            <td>${format(total.service)}</td>
            <td>${format(total.misc)}</td>
            <td>${format(total.station)}</td>
            <td>${format(total.net)}</td>
            <td>${format(total.rows)}</td>
        </tr>
    `;

    html += "</table></div>";
    return html;
}

/* -------------------------
   PDF DOWNLOAD (SHORT SUMMARY)
-------------------------- */
async function downloadPdfSummary() {
    if (!latestTotals) return;

    const { jsPDF } = window.jspdf;
    const doc = new jsPDF({ unit: "pt" });

    // FORCE SAFE FONT
    doc.setFont("helvetica", "normal");

    const today = new Date();
    const dateStr = today.toLocaleDateString("en-IN");

    const tatNet = latestTotals.TAKTAL.net || 0;
    const otherNet = latestTotals.OTHER.net || 0;
    const grandNet = tatNet + otherNet;

    let y = 40;

    doc.setFontSize(18);
    doc.text("Ticket Profit Summary", 40, y);
    y += 30;

    doc.setFontSize(12);
    doc.text(`Date: ${dateStr}`, 40, y);
    y += 30;

    doc.setFontSize(14);
    doc.text("Takal Quota Total Profit:", 40, y);
    doc.text(`Rs ${tatNet.toFixed(2)}`, 520, y, { align: "right" });
    y += 24;

    doc.setFontSize(12);
    doc.text("Tatkal Quota Tickets:", 40, y);
    doc.text(`${latestTotals.TAKTAL.rows}`, 520, y, { align: "right" });
    y += 24;

    doc.setFontSize(14);
    doc.text("Other Quota Total Profit:", 40, y);
    doc.text(`Rs ${otherNet.toFixed(2)}`, 520, y, { align: "right" });
    y += 24;

    doc.setFontSize(12);
    doc.text("Other Quota Tickets:", 40, y);
    doc.text(`${latestTotals.OTHER.rows}`, 520, y, { align: "right" });
    y += 24;

    doc.setFontSize(15);
    doc.text("Grand Total Profit (All Quotas):", 40, y);
    doc.text(`Rs ${grandNet.toFixed(2)}`, 520, y, { align: "right" });
    y += 40;

    // CLIENT BREAK-UP
    if (latestQuotas) {
        doc.setFontSize(14);
        doc.text("Break-up by Client Type (Net Profit)", 40, y);
        y += 26;

        doc.setFontSize(12);

        ["TAKTAL", "OTHER"].forEach(q => {
            const qData = latestQuotas[q];
            if (!qData) return;

            doc.setFontSize(13);
            doc.text(`${q} Quota`, 40, y);
            y += 20;

            for (const type of ["COUNTER", "YTSK", "MISC", "OTHER"]) {
                const x = qData[type];
                doc.text(`- ${type}`, 60, y);
                doc.text(`Rs ${(x.net || 0).toFixed(2)}  (${x.rows} tickets)`, 520, y, { align: "right" });
                y += 18;
            }

            y += 14;
        });
    }

    // SAVE FILE
    doc.save(`ticket_day_summary_${today.getFullYear()}_${today.getMonth()+1}_${today.getDate()}.pdf`);
}
