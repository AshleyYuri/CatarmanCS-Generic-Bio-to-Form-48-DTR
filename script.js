let parsedEmployees = [];
let sourceWorkbook = null;
let generationMode = "selected";

const fileInput = document.getElementById("fileInput");
const generateBtn = document.getElementById("generateBtn");
const generateAllBtn = document.getElementById("generateAllBtn");
const downloadBtn = document.getElementById("downloadBtn");
const printBtn = document.getElementById("printBtn");
const previewArea = document.getElementById("previewArea");
const statusBox = document.getElementById("status");
const monthInput = document.getElementById("monthInput");
const employeeFilter = document.getElementById("employeeFilter");
const inChargeNameInput = document.getElementById("inChargeName");
const regularHoursInput = document.getElementById("regularHours");
const saturdayHoursInput = document.getElementById("saturdayHours");
const paperSizeInput = document.getElementById("paperSize");

generateBtn?.addEventListener("click", () => {
    generationMode = "selected";
    processFile();
});

generateAllBtn?.addEventListener("click", () => {
    generationMode = "all";
    processFile();
});

downloadBtn?.addEventListener("click", downloadExcel);
printBtn?.addEventListener("click", () => window.print());

employeeFilter?.addEventListener("change", () => {
    generationMode = "selected";
    renderPreview();
});
monthInput?.addEventListener("input", renderPreview);
inChargeNameInput?.addEventListener("input", renderPreview);
regularHoursInput?.addEventListener("input", renderPreview);
saturdayHoursInput?.addEventListener("input", renderPreview);
paperSizeInput?.addEventListener("change", renderPreview);

function setStatus(message, isError = false) {
    if (!statusBox) return;
    statusBox.textContent = message;
    statusBox.style.color = isError ? "#b42318" : "#1d4f91";
}

function processFile() {
    const file = fileInput?.files?.[0];
    if (!file) {
        setStatus("Please upload the attendance file first.", true);
        return;
    }

    const reader = new FileReader();
    reader.onload = function (e) {
        try {
            const data = new Uint8Array(e.target.result);
            sourceWorkbook = XLSX.read(data, { type: "array" });

            parsedEmployees = parseBrandWorkbook(sourceWorkbook);

            if (!parsedEmployees.length) {
                previewArea.innerHTML = "";
                employeeFilter.innerHTML = `<option value="">All Employees</option>`;
                setStatus("No employee data found in the uploaded workbook.", true);
                return;
            }

            const detectedMonth = detectMonthFromWorkbook(sourceWorkbook);
            if (detectedMonth && monthInput) {
                monthInput.value = detectedMonth;
            }

            populateEmployeeFilter(parsedEmployees);
            renderPreview();

            setStatus(
                generationMode === "all"
                    ? `Generated all employees: ${parsedEmployees.length} DTR(s), 3 copies per page.`
                    : `Generated selected preview successfully.`
            );
        } catch (error) {
            console.error(error);
            setStatus(`Failed to read or parse the Excel file: ${error.message}`, true);
        }
    };

    reader.readAsArrayBuffer(file);
}

function parseBrandWorkbook(workbook) {
    const attSheetName = findAttSheetName(workbook);
    if (!attSheetName) return [];

    const deptMap = buildDepartmentMap(workbook);

    const sheet = workbook.Sheets[attSheetName];
    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });

    return parseAttDetailRows(rows, deptMap);
}

function findAttSheetName(workbook) {
    if (!workbook?.SheetNames?.length) return "";

    const exact = workbook.SheetNames.find(name =>
        normalizeCell(name).toLowerCase() === "att.log report"
    );
    if (exact) return exact;

    const detailNamed = workbook.SheetNames.find(name =>
        normalizeCell(name).toLowerCase() === "detail"
    );
    if (detailNamed) return detailNamed;

    for (const name of workbook.SheetNames) {
        const ws = workbook.Sheets[name];
        const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
        const firstCell = normalizeCell(rows?.[0]?.[0] || "");
        if (firstCell.toLowerCase() === "detail") {
            return name;
        }
    }

    return "";
}

function buildDepartmentMap(workbook) {
    const map = new Map();

    const summaryName = workbook.SheetNames.find(name =>
        normalizeCell(name).toLowerCase() === "summary"
    );

    if (!summaryName) return map;

    const ws = workbook.Sheets[summaryName];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });

    for (let r = 0; r < rows.length; r++) {
        const row = (rows[r] || []).map(normalizeCell);
        if (!row.length) continue;

        const idCell = row[0];
        const nameCell = row[1];
        const deptCell = row[2];

        if (/^\d+$/.test(idCell) && nameCell) {
            map.set(String(idCell), {
                name: nameCell,
                department: deptCell || ""
            });
        }
    }

    return map;
}

function parseAttDetailRows(rows, deptMap) {
    const employees = [];
    if (!Array.isArray(rows) || !rows.length) return employees;

    let headerRowIndex = -1;
    let dayColumns = [];

    for (let r = 0; r < rows.length; r++) {
        const row = (rows[r] || []).map(normalizeCell);

        const numericCols = row
            .map((cell, colIndex) => ({ cell, colIndex }))
            .filter(item => /^\d{1,2}$/.test(item.cell))
            .map(item => ({ dayNumber: Number(item.cell), colIndex: item.colIndex }))
            .filter(item => item.dayNumber >= 1 && item.dayNumber <= 31);

        if (numericCols.length >= 20) {
            headerRowIndex = r;
            dayColumns = numericCols;
            break;
        }
    }

    if (headerRowIndex === -1 || !dayColumns.length) return employees;

    for (let r = headerRowIndex + 1; r < rows.length - 1; r++) {
        const row = (rows[r] || []).map(normalizeCell);
        const idIndex = row.findIndex(cell => cell === "ID:");
        if (idIndex === -1) continue;

        const employeeId = normalizeCell(row[idIndex + 2] || row[idIndex + 1] || "");
        const nameIndex = row.findIndex(cell => /^name:?$/i.test(cell));

        let employeeName =
            nameIndex !== -1
                ? normalizeCell(row[nameIndex + 3] || row[nameIndex + 2] || row[nameIndex + 1] || "")
                : "";

        let department = "";

        if (deptMap.has(employeeId)) {
            const info = deptMap.get(employeeId);
            if (!employeeName) employeeName = info.name || "";
            department = info.department || "";
        }

        const logRow = (rows[r + 1] || []).map(normalizeCell);

        const logs = [];
        for (let day = 1; day <= 31; day++) {
            const dayCol = dayColumns.find(item => item.dayNumber === day);
            const rawValue = dayCol ? normalizeCell(logRow[dayCol.colIndex] || "") : "";
            logs.push(buildDayLogFromCell(day, rawValue, department));
        }

        employees.push({
            employeeId,
            name: employeeName || `Employee ${employeeId}`,
            department,
            logs
        });

        r += 1;
    }

    return employees;
}

function buildDayLogFromCell(dayNumber, rawValue, department = "") {
    const clean = normalizeCell(rawValue);

    if (!clean) {
        return emptyLog(dayNumber);
    }

    const times = extractCompactTimes(clean);
    const slots = assignTimesToSlots(times);
    const mapped = mapFourSlotsToForm48(slots, department);

    return {
        dayNumber,
        ...mapped
    };
}
function extractCompactTimes(text) {
    const rawTimes = normalizeCell(text)
        .split(/\r?\n/)
        .map(v => normalizeTime(v))
        .filter(Boolean)
        .filter(v => v !== "00:00")
        .sort((a, b) => toMinutes(a) - toMinutes(b));

    const cleaned = [];

    for (const time of rawTimes) {
        const mins = toMinutes(time);

        if (!cleaned.length) {
            cleaned.push(time);
            continue;
        }

        const lastMins = toMinutes(cleaned[cleaned.length - 1]);

        // ignore duplicate or near-duplicate punch within 1 minute
        if (mins - lastMins <= 1) {
            continue;
        }

        cleaned.push(time);
    }

    return cleaned;
}

function assignTimesToSlots(times) {
    const punches = times
        .map(normalizeTime)
        .filter(Boolean)
        .map(t => ({
            text: t,
            mins: toMinutes(t)
        }))
        .filter(p => p.mins !== null)
        .sort((a, b) => a.mins - b.mins);

    let amIn = "";
    let amOut = "";
    let pmIn = "";
    let pmOut = "";

    const morningInCandidates = punches.filter(p => p.mins < hm("10:30"));
    if (morningInCandidates.length) {
        amIn = morningInCandidates[0].text;
    }

    const afternoonOutCandidates = punches.filter(
        p => p.mins >= hm("15:00") && p.mins <= hm("22:00")
    );
    if (afternoonOutCandidates.length) {
        pmOut = afternoonOutCandidates[afternoonOutCandidates.length - 1].text;
    }

    const noonCandidates = punches.filter(
        p => p.mins >= hm("10:30") && p.mins <= hm("13:00")
    );

    if (noonCandidates.length === 1) {
        if (noonCandidates[0].mins <= hm("12:30")) {
            amOut = noonCandidates[0].text;
        } else {
            pmIn = noonCandidates[0].text;
        }
    } else if (noonCandidates.length >= 2) {
        amOut = noonCandidates[0].text;
        pmIn = noonCandidates[1].text;
    }

    return [amIn, amOut, pmIn, pmOut];
}

function mapFourSlotsToForm48(slots, department = "") {
    const amArrival = slots[0] || "";
    const amDeparture = slots[1] || "";
    const pmArrival = slots[2] || "";
    const pmDeparture = slots[3] || "";

    const undertime = computeUndertimeByDepartment(
        amArrival,
        amDeparture,
        pmArrival,
        pmDeparture,
        department
    );

    const hasAnyTime = !!(amArrival || amDeparture || pmArrival || pmDeparture);

    return {
        amArrival,
        amDeparture,
        pmArrival,
        pmDeparture,
        undertimeHours: undertime.hours,
        undertimeMinutes: undertime.minutes,
        status: hasAnyTime ? "Present" : ""
    };
}

function getScheduleByDepartment(department = "") {
    const dept = normalizeCell(department).toLowerCase();

    if (dept.includes("non teaching") || dept.includes("non-teaching")) {
        return {
            type: "Non-Teaching",
            amIn: "08:00",
            amOut: "12:00",
            pmIn: "13:00",
            pmOut: "17:00"
        };
    }

    if (dept.includes("teaching")) {
        return {
            type: "Teaching",
            amIn: "07:15",
            amOut: "11:45",
            pmIn: "13:00",
            pmOut: "16:30"
        };
    }

    return {
        type: "Default",
        amIn: "07:15",
        amOut: "11:45",
        pmIn: "13:00",
        pmOut: "16:30"
    };
}

function computeUndertimeByDepartment(amArrival, amDeparture, pmArrival, pmDeparture, department = "") {
    const schedule = getScheduleByDepartment(department);

    let totalUndertimeMinutes = 0;

    const actualAmIn = toMinutes(amArrival);
    const actualAmOut = toMinutes(amDeparture);
    const actualPmIn = toMinutes(pmArrival);
    const actualPmOut = toMinutes(pmDeparture);

    const officialAmIn = toMinutes(schedule.amIn);
    const officialAmOut = toMinutes(schedule.amOut);
    const officialPmIn = toMinutes(schedule.pmIn);
    const officialPmOut = toMinutes(schedule.pmOut);

    if (actualAmIn !== null && actualAmIn > officialAmIn) {
        totalUndertimeMinutes += actualAmIn - officialAmIn;
    }

    if (actualAmOut !== null && actualAmOut < officialAmOut) {
        totalUndertimeMinutes += officialAmOut - actualAmOut;
    }

    if (actualPmIn !== null && actualPmIn > officialPmIn) {
        totalUndertimeMinutes += actualPmIn - officialPmIn;
    }

    if (actualPmOut !== null && actualPmOut < officialPmOut) {
        totalUndertimeMinutes += officialPmOut - actualPmOut;
    }

    return {
        hours: totalUndertimeMinutes ? Math.floor(totalUndertimeMinutes / 60) : "",
        minutes: totalUndertimeMinutes ? totalUndertimeMinutes % 60 : ""
    };
}

function populateEmployeeFilter(employees) {
    employeeFilter.innerHTML = `<option value="">All Employees</option>`;
    employees.forEach((emp, index) => {
        const option = document.createElement("option");
        option.value = String(index);
        option.textContent = `${emp.name}${emp.employeeId ? " (" + emp.employeeId + ")" : ""}`;
        employeeFilter.appendChild(option);
    });
}

function getEmployeesToRender() {
    if (!parsedEmployees.length) return [];

    if (generationMode === "all") return parsedEmployees;

    const selected = employeeFilter ? employeeFilter.value : "";
    return selected === ""
        ? parsedEmployees
        : [parsedEmployees[Number(selected)]].filter(Boolean);
}

function detectMonthFromWorkbook(workbook) {
    for (const name of workbook.SheetNames) {
        const ws = workbook.Sheets[name];
        const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });

        for (const row of rows) {
            for (const cell of row) {
                const text = normalizeCell(cell);
                const match =
                    text.match(/(\d{4})[.\-](\d{2})[.\-]\d{2}\s*~\s*(\d{4})[.\-](\d{2})[.\-]\d{2}/);
                if (match) {
                    return `${match[1]}-${match[2]}`;
                }
            }
        }
    }
    return "";
}

function getPreviewConfig() {
    return {
        titleTop: "9px",
        titleMain: "12px",
        divider: "8px",
        metaLabel: "7px",
        metaLine: "7.2px",
        metaNote: "5.5px",
        hours: "6.5px",
        table: "6.7px",
        subhead: "6.1px",
        certification: "5.8px",
        verified: "6.2px",
        incharge: "6.5px",
        inchargeLabel: "5.8px",
        dailyRowHeight: "10px",
        lineHeight: "1"
    };
}

function renderPreview() {
    if (!previewArea) return;

    if (!parsedEmployees.length) {
        previewArea.innerHTML = "";
        return;
    }

    const employeesToShow = getEmployeesToRender();
    const monthText = formatMonthDisplay(monthInput?.value || "");
    const inChargeName = inChargeNameInput?.value?.trim() || "";
    const regularHours = regularHoursInput?.value?.trim() || "";
    const saturdayHours = saturdayHoursInput?.value?.trim() || "";
    const paperSize = paperSizeInput?.value || "legal";
    const cfg = getPreviewConfig();

    previewArea.innerHTML = employeesToShow.map(emp => `
        <div class="form48-page ${paperSize}">
            <div class="form48-row">
                ${buildForm48CopyHTML(emp, monthText, regularHours, saturdayHours, inChargeName, cfg)}
                <div class="cut-gap"></div>
                ${buildForm48CopyHTML(emp, monthText, regularHours, saturdayHours, inChargeName, cfg)}
                <div class="cut-gap"></div>
                ${buildForm48CopyHTML(emp, monthText, regularHours, saturdayHours, inChargeName, cfg)}
            </div>
        </div>
    `).join("");
}

function buildForm48CopyHTML(emp, monthText, regularHours, saturdayHours, inChargeName, cfg) {
    const totals = summarizeUndertime(emp.logs);

    return `
        <div class="form48-copy">
            <div class="copy-top">
                <div class="form48-header">
                    <div class="form48-title-top" style="font-size:${cfg.titleTop}">Civil Service Form No. 48</div>
                    <div class="form48-title-main" style="font-size:${cfg.titleMain}">DAILY TIME RECORD</div>
                    <div class="form48-divider" style="font-size:${cfg.divider}">-----o0o-----</div>
                </div>

                <div class="meta-label" style="font-size:${cfg.metaLabel}">&nbsp;</div>
                <div class="meta-line" style="font-size:${cfg.metaLine}">${escapeHtml(emp.name)}</div>
                <div class="meta-note" style="font-size:${cfg.metaNote}">(Name)</div>

                <div class="meta-label" style="font-size:${cfg.metaLabel}">For the month of</div>
                <div class="meta-line" style="font-size:${cfg.metaLine}">${escapeHtml(monthText)}</div>

                <div class="hours-block" style="font-size:${cfg.hours}">
                    <div>Official hours for arrival and departure</div>
                    <div class="hours-row">
                        <div>Regular days</div>
                        <div class="hours-value">${escapeHtml(regularHours)}</div>
                    </div>
                    <div class="hours-row">
                        <div>Saturdays</div>
                        <div class="hours-value">${escapeHtml(saturdayHours)}</div>
                    </div>
                </div>

                <table class="form48-table" style="font-size:${cfg.table}">
                    <thead>
                        <tr>
                            <th rowspan="2" style="width:10%;">Day</th>
                            <th colspan="2" style="width:30%;">A.M.</th>
                            <th colspan="2" style="width:30%;">P.M.</th>
                            <th colspan="2" style="width:30%;">Undertime</th>
                        </tr>
                        <tr class="subhead" style="font-size:${cfg.subhead}">
                            <th>Arrival</th>
                            <th>Depar-ture</th>
                            <th>Arrival</th>
                            <th>Depar-ture</th>
                            <th>Hours</th>
                            <th>Min-utes</th>
                        </tr>
                    </thead>
                    <tbody>
                        ${(emp.logs || []).map(log => `
                            <tr style="height:${cfg.dailyRowHeight}; line-height:${cfg.lineHeight}">
                                <td>${log.dayNumber || ""}</td>
                                <td>${displayTime(log, "amArrival")}</td>
                                <td>${displayTime(log, "amDeparture")}</td>
                                <td>${displayTime(log, "pmArrival")}</td>
                                <td>${displayTime(log, "pmDeparture")}</td>
                                <td>${displayUndertime(log, "hours")}</td>
                                <td>${displayUndertime(log, "minutes")}</td>
                            </tr>
                        `).join("")}
                        <tr class="total-row" style="height:${cfg.dailyRowHeight}; line-height:${cfg.lineHeight}">
                            <td>Total</td>
                            <td></td>
                            <td></td>
                            <td></td>
                            <td></td>
                            <td>${totals.hours}</td>
                            <td>${totals.minutes}</td>
                        </tr>
                    </tbody>
                </table>
            </div>

            <div class="copy-bottom">
                <div class="certification" style="font-size:${cfg.certification}">
                    I certify on my honor that the above is a true and correct report of the hours of work performed,
                    record of which was made daily at the time of arrival and departure from office.
                </div>

                <div class="verified" style="font-size:${cfg.verified}">
                    <strong>VERIFIED as to the prescribed office hours:</strong>
                    <div class="incharge-wrap">
                        <div class="incharge-line" style="font-size:${cfg.incharge}">${escapeHtml(inChargeName)}</div>
                        <div class="incharge-label" style="font-size:${cfg.inchargeLabel}">In Charge</div>
                    </div>
                </div>
            </div>
        </div>
    `;
}

function displayTime(log, key) {
    return escapeHtml(log[key] || "");
}

function displayUndertime(log, type) {
    return type === "hours" ? (log.undertimeHours ?? "") : (log.undertimeMinutes ?? "");
}

function summarizeUndertime(logs) {
    let totalMinutes = 0;

    (logs || []).forEach(log => {
        const hours = Number(log.undertimeHours || 0);
        const minutes = Number(log.undertimeMinutes || 0);
        totalMinutes += (hours * 60) + minutes;
    });

    return {
        hours: totalMinutes ? Math.floor(totalMinutes / 60) : "",
        minutes: totalMinutes ? totalMinutes % 60 : ""
    };
}

async function downloadExcel() {
    if (!parsedEmployees.length) {
        setStatus("No generated DTR to export yet.", true);
        return;
    }

    if (typeof ExcelJS === "undefined") {
        setStatus("ExcelJS library is missing.", true);
        return;
    }

    if (typeof saveAs === "undefined") {
        setStatus("FileSaver library is missing.", true);
        return;
    }

    try {
        const workbook = new ExcelJS.Workbook();
        workbook.creator = "ChatGPT";
        workbook.created = new Date();

        const employeesToExport = getEmployeesToRender();
        const monthText = formatMonthDisplay(monthInput?.value || "");
        const regularHours = regularHoursInput?.value?.trim() || "";
        const saturdayHours = saturdayHoursInput?.value?.trim() || "";
        const inChargeName = inChargeNameInput?.value?.trim() || "";
        const paperSize = paperSizeInput?.value || "legal";

        for (const emp of employeesToExport) {
            const uniqueSheetName = getUniqueSheetName(
                workbook,
                `${emp.name}${emp.employeeId ? " - " + emp.employeeId : ""}`
            );

            const ws = workbook.addWorksheet(uniqueSheetName, {
                pageSetup: {
                    paperSize: paperSize === "folio" ? 14 : paperSize === "a4" ? 9 : 5,
                    orientation: "landscape",
                    fitToPage: true,
                    fitToWidth: 1,
                    fitToHeight: 1,
                    margins: {
                        left: 0.05,
                        right: 0.05,
                        top: 0.05,
                        bottom: 0.05,
                        header: 0.03,
                        footer: 0.03
                    }
                }
            });

            buildExcelHorizontalTriplicate(ws, emp, {
                monthText,
                regularHours,
                saturdayHours,
                inChargeName
            });
        }

        const buffer = await workbook.xlsx.writeBuffer();
        const filename =
            generationMode === "all"
                ? "CS_Form48_Brand_AllEmployees_3Copies.xlsx"
                : "CS_Form48_Brand_Selected_3Copies.xlsx";

        saveAs(
            new Blob([buffer], {
                type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            }),
            filename
        );

        setStatus("Landscape Excel downloaded successfully.");
    } catch (error) {
        console.error(error);
        setStatus(`Failed to generate the Excel file: ${error.message}`, true);
    }
}

function buildExcelHorizontalTriplicate(ws, emp, options) {
    const { monthText, regularHours, saturdayHours, inChargeName } = options;

    const leftStart = 1;
    const midStart = 10;
    const rightStart = 19;

    ws.columns = [
        { width: 6.8 }, { width: 8.3 }, { width: 8.3 }, { width: 8.3 }, { width: 8.3 }, { width: 6.4 }, { width: 6.4 }, { width: 1.3 }, { width: 1.3 },
        { width: 6.8 }, { width: 8.3 }, { width: 8.3 }, { width: 8.3 }, { width: 8.3 }, { width: 6.4 }, { width: 6.4 }, { width: 1.3 }, { width: 1.3 },
        { width: 6.8 }, { width: 8.3 }, { width: 8.3 }, { width: 8.3 }, { width: 8.3 }, { width: 6.4 }, { width: 6.4 }
    ];

    const center = { vertical: "middle", horizontal: "center", wrapText: true };
    const leftAlign = { vertical: "middle", horizontal: "left", wrapText: true };
    const thinBorder = {
        top: { style: "thin" },
        left: { style: "thin" },
        bottom: { style: "thin" },
        right: { style: "thin" }
    };
    const dashedGap = {
        left: { style: "dashed" },
        right: { style: "dashed" }
    };

    buildSingleHorizontalCopy(ws, leftStart, emp, monthText, regularHours, saturdayHours, inChargeName, center, leftAlign, thinBorder);
    buildSingleHorizontalCopy(ws, midStart, emp, monthText, regularHours, saturdayHours, inChargeName, center, leftAlign, thinBorder);
    buildSingleHorizontalCopy(ws, rightStart, emp, monthText, regularHours, saturdayHours, inChargeName, center, leftAlign, thinBorder);

    for (let r = 1; r <= 60; r++) {
        if (!ws.getRow(r).height) ws.getRow(r).height = 13;
        [8, 9, 17, 18].forEach(col => {
            ws.getCell(r, col).border = dashedGap;
        });
    }
}

function buildSingleHorizontalCopy(ws, startCol, emp, monthText, regularHours, saturdayHours, inChargeName, center, leftAlign, thinBorder) {
    const totals = summarizeUndertime(emp.logs);
    const col = i => ws.getColumn(startCol + i - 1).letter;

    const A = col(1), B = col(2), C = col(3), D = col(4), E = col(5), F = col(6), G = col(7);

    ws.mergeCells(`${A}1:${G}1`);
    ws.getCell(`${A}1`).value = "Civil Service Form No. 48";
    ws.getCell(`${A}1`).font = { bold: true, size: 9.4 };
    ws.getCell(`${A}1`).alignment = center;

    ws.mergeCells(`${A}2:${G}2`);
    ws.getCell(`${A}2`).value = "DAILY TIME RECORD";
    ws.getCell(`${A}2`).font = { bold: true, size: 10.9 };
    ws.getCell(`${A}2`).alignment = center;

    ws.mergeCells(`${A}3:${G}3`);
    ws.getCell(`${A}3`).value = "-----o0o-----";
    ws.getCell(`${A}3`).font = { size: 7.9 };
    ws.getCell(`${A}3`).alignment = center;

    ws.mergeCells(`${B}5:${F}5`);
    ws.getCell(`${B}5`).value = emp.name;
    ws.getCell(`${B}5`).font = { bold: true, size: 8.1 };
    ws.getCell(`${B}5`).alignment = center;
    ws.getCell(`${B}5`).border = { bottom: { style: "thin" } };

    ws.mergeCells(`${B}6:${F}6`);
    ws.getCell(`${B}6`).value = "(Name)";
    ws.getCell(`${B}6`).font = { size: 6.5 };
    ws.getCell(`${B}6`).alignment = center;

    ws.getCell(`${A}8`).value = "For the month of";
    ws.getCell(`${A}8`).font = { size: 7 };

    ws.mergeCells(`${C}8:${G}8`);
    ws.getCell(`${C}8`).value = monthText;
    ws.getCell(`${C}8`).font = { bold: true, size: 7.7 };
    ws.getCell(`${C}8`).alignment = center;
    ws.getCell(`${C}8`).border = { bottom: { style: "thin" } };

    ws.mergeCells(`${A}10:${G}10`);
    ws.getCell(`${A}10`).value = "Official hours for arrival and departure";
    ws.getCell(`${A}10`).font = { size: 7 };
    ws.getCell(`${A}10`).alignment = leftAlign;

    ws.getCell(`${A}11`).value = "Regular days";
    ws.getCell(`${A}11`).font = { size: 7 };
    ws.mergeCells(`${C}11:${G}11`);
    ws.getCell(`${C}11`).value = regularHours;
    ws.getCell(`${C}11`).font = { size: 7 };
    ws.getCell(`${C}11`).border = { bottom: { style: "thin" } };

    ws.getCell(`${A}12`).value = "Saturdays";
    ws.getCell(`${A}12`).font = { size: 7 };
    ws.mergeCells(`${C}12:${G}12`);
    ws.getCell(`${C}12`).value = saturdayHours;
    ws.getCell(`${C}12`).font = { size: 7 };
    ws.getCell(`${C}12`).border = { bottom: { style: "thin" } };

    ws.mergeCells(`${A}14:${A}15`);
    ws.getCell(`${A}14`).value = "Day";
    ws.getCell(`${A}14`).font = { bold: true, size: 7 };
    ws.getCell(`${A}14`).alignment = center;

    ws.mergeCells(`${B}14:${C}14`);
    ws.getCell(`${B}14`).value = "A.M.";
    ws.getCell(`${B}14`).font = { bold: true, size: 7 };
    ws.getCell(`${B}14`).alignment = center;

    ws.mergeCells(`${D}14:${E}14`);
    ws.getCell(`${D}14`).value = "P.M.";
    ws.getCell(`${D}14`).font = { bold: true, size: 7 };
    ws.getCell(`${D}14`).alignment = center;

    ws.mergeCells(`${F}14:${G}14`);
    ws.getCell(`${F}14`).value = "Undertime";
    ws.getCell(`${F}14`).font = { bold: true, size: 7 };
    ws.getCell(`${F}14`).alignment = center;

    ws.getCell(`${B}15`).value = "Arrival";
    ws.getCell(`${C}15`).value = "Departure";
    ws.getCell(`${D}15`).value = "Arrival";
    ws.getCell(`${E}15`).value = "Departure";
    ws.getCell(`${F}15`).value = "Hours";
    ws.getCell(`${G}15`).value = "Minutes";

    [B, C, D, E, F, G].forEach(letter => {
        ws.getCell(`${letter}15`).font = { bold: true, size: 6.5 };
        ws.getCell(`${letter}15`).alignment = center;
    });

    let rowNum = 16;

    for (let i = 0; i < 31; i++) {
        const log = emp.logs[i] || emptyLog(i + 1);

        ws.getCell(`${A}${rowNum}`).value = log.dayNumber || (i + 1);
        ws.getCell(`${B}${rowNum}`).value = log.amArrival || "";
        ws.getCell(`${C}${rowNum}`).value = log.amDeparture || "";
        ws.getCell(`${D}${rowNum}`).value = log.pmArrival || "";
        ws.getCell(`${E}${rowNum}`).value = log.pmDeparture || "";
        ws.getCell(`${F}${rowNum}`).value = log.undertimeHours || "";
        ws.getCell(`${G}${rowNum}`).value = log.undertimeMinutes || "";
        rowNum++;
    }

    ws.getCell(`${A}${rowNum}`).value = "Total";
    ws.getCell(`${F}${rowNum}`).value = totals.hours;
    ws.getCell(`${G}${rowNum}`).value = totals.minutes;

    for (let r = 14; r <= rowNum; r++) {
        [A, B, C, D, E, F, G].forEach(letter => {
            ws.getCell(`${letter}${r}`).border = thinBorder;
            ws.getCell(`${letter}${r}`).alignment = center;
            if (!ws.getCell(`${letter}${r}`).font || !ws.getCell(`${letter}${r}`).font.size) {
                ws.getCell(`${letter}${r}`).font = { size: 6.5 };
            }
        });
    }

    const gap = 2;

    ws.mergeCells(`${A}${rowNum + gap}:${G}${rowNum + gap}`);
    ws.getCell(`${A}${rowNum + gap}`).value =
        "I certify on my honor that the above is a true and correct report of the hours of work performed,";
    ws.getCell(`${A}${rowNum + gap}`).font = { size: 7.5 };
    ws.getCell(`${A}${rowNum + gap}`).alignment = {
        ...leftAlign,
        wrapText: true
    };
    ws.getRow(rowNum + gap).height = 18;

    ws.mergeCells(`${A}${rowNum + gap + 1}:${G}${rowNum + gap + 1}`);
    ws.getCell(`${A}${rowNum + gap + 1}`).value =
        "record of which was made daily at the time of arrival and departure from office.";
    ws.getCell(`${A}${rowNum + gap + 1}`).font = { size: 7.5 };
    ws.getCell(`${A}${rowNum + gap + 1}`).alignment = {
        ...leftAlign,
        wrapText: true
    };
    ws.getRow(rowNum + gap + 1).height = 18;

    ws.mergeCells(`${A}${rowNum + gap + 2}:${G}${rowNum + gap + 2}`);
    ws.getCell(`${A}${rowNum + gap + 2}`).border = {
        bottom: { style: "thin" }
    };

    ws.mergeCells(`${A}${rowNum + gap + 3}:${G}${rowNum + gap + 3}`);
    ws.getCell(`${A}${rowNum + gap + 3}`).value =
        "VERIFIED as to the prescribed office hours:";
    ws.getCell(`${A}${rowNum + gap + 3}`).font = { bold: true, size: 8 };
    ws.getCell(`${A}${rowNum + gap + 3}`).alignment = leftAlign;

    ws.mergeCells(`${D}${rowNum + gap + 5}:${G}${rowNum + gap + 5}`);
    ws.getCell(`${D}${rowNum + gap + 5}`).value = inChargeName;
    ws.getCell(`${D}${rowNum + gap + 5}`).font = { bold: true, size: 8.8 };
    ws.getCell(`${D}${rowNum + gap + 5}`).alignment = center;
    ws.getCell(`${D}${rowNum + gap + 5}`).border = {
        bottom: { style: "thin" }
    };

    ws.mergeCells(`${D}${rowNum + gap + 6}:${G}${rowNum + gap + 6}`);
    ws.getCell(`${D}${rowNum + gap + 6}`).value = "In Charge";
    ws.getCell(`${D}${rowNum + gap + 6}`).font = { size: 8 };
    ws.getCell(`${D}${rowNum + gap + 6}`).alignment = center;
}

function safeSheetName(name) {
    return String(name || "DTR")
        .replace(/[\\/*?:[\]]/g, "")
        .trim()
        .slice(0, 31) || "DTR";
}

function getUniqueSheetName(workbook, baseName) {
    const cleanedBase = safeSheetName(baseName);
    const existingNames = new Set(workbook.worksheets.map(ws => ws.name));

    if (!existingNames.has(cleanedBase)) {
        return cleanedBase;
    }

    let counter = 2;
    while (true) {
        const suffix = ` (${counter})`;
        const maxBaseLength = 31 - suffix.length;
        const candidate = `${cleanedBase.slice(0, maxBaseLength)}${suffix}`;

        if (!existingNames.has(candidate)) {
            return candidate;
        }

        counter++;
    }
}

function emptyLog(dayNumber) {
    return {
        dayNumber,
        amArrival: "",
        amDeparture: "",
        pmArrival: "",
        pmDeparture: "",
        undertimeHours: "",
        undertimeMinutes: "",
        status: ""
    };
}

function normalizeCell(cell) {
    if (cell === null || cell === undefined) return "";
    return String(cell).trim();
}

function normalizeTime(value) {
    const str = normalizeCell(value);
    if (!/^\d{1,2}:\d{2}$/.test(str)) return "";

    const [h, m] = str.split(":").map(Number);
    if (Number.isNaN(h) || Number.isNaN(m)) return "";
    if (h < 0 || h > 23 || m < 0 || m > 59) return "";

    return `${String(h).padStart(2, "0")}:${String(m).padStart(2, "0")}`;
}

function isTimeString(value) {
    return /^\d{1,2}:\d{2}$/.test(String(value).trim());
}

function toMinutes(timeStr) {
    if (!isTimeString(timeStr)) return null;
    const [h, m] = String(timeStr).split(":").map(Number);
    return (h * 60) + m;
}

function hm(timeStr) {
    return toMinutes(timeStr);
}

function formatMonthDisplay(value) {
    if (!value) return "";
    const [year, month] = value.split("-").map(Number);
    if (!year || !month) return "";

    const date = new Date(year, month - 1, 1);
    return date.toLocaleDateString("en-US", {
        month: "long",
        year: "numeric"
    });
}

function escapeHtml(str) {
    return String(str ?? "")
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;");
}