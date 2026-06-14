// ClassFlow Data Extractor Core Logic

// App State
let state = {
    excelData: [],        // 2D Array of Excel data (including headers as row 0)
    excelHeaders: [],     // Array of header names
    originalRows: [],     // Backup of excel rows (excluding header)
    currentRows: [],      // Active workspace rows carrying accumulated changes
    parsedStudents: [],   // Data extracted from pasted WhatsApp text
    mappedColumns: {},    // Mapping: whatsappFieldKey -> excelHeaderIndex
    mergedData: [],       // Final output data (headers + rows)
    changedCells: {},     // Tracking changes: rowIdx_colIdx -> {oldVal, newVal}
    newStudents: [],      // Students from WhatsApp that couldn't be matched
    fileName: "",
    workbook: null,
    sheetName: ""
};

// WhatsApp Field Keys and Human Lables
const WHATSAPP_FIELDS = [
    { key: "name", label: "Student Name", icon: "👤" },
    { key: "classSec", label: "Class & Section", icon: "🏫" },
    { key: "motherName", label: "Mother Name", icon: "👩" },
    { key: "admissionNum", label: "Admission Num", icon: "🆔" },
    { key: "rollNum", label: "Roll Number", icon: "🔢" },
    { key: "house", label: "House", icon: "🏠" },
    { key: "transport", label: "Transport Availed", icon: "🚌" },
    { key: "pickupRoute", label: "Pick-up Route", icon: "📍" },
    { key: "dropoffRoute", label: "Drop-off Route", icon: "🏁" },
    { key: "bloodGroup", label: "Blood Group", icon: "🩸" },
    { key: "dob", label: "Date of Birth", icon: "📅" },
    { key: "aadhaarNum", label: "Aadhaar Num", icon: "💳" },
    { key: "apaar", label: "APAAR ID", icon: "🎓" },
    { key: "pen", label: "Permanent Education Number (PEN)", icon: "🏛️" },
    { key: "address", label: "Address", icon: "🗺️" },
    { key: "fatherWhatsapp", label: "Father WhatsApp No", icon: "📞" },
    { key: "motherWhatsapp", label: "Mother WhatsApp No", icon: "📞" },
    { key: "primaryWhatsapp", label: "Primary WhatsApp", icon: "📱" }
];

// Initialize DOM Elements
document.addEventListener("DOMContentLoaded", () => {
    setupNavigation();
    setupFileUpload();
    setupSettings();
    setupEventListeners();
    
    // Check if API key exists in local storage
    const savedKey = localStorage.getItem("gemini_api_key");
    const savedModel = localStorage.getItem("gemini_api_model");
    if (savedKey) {
        document.getElementById("api-key").value = savedKey;
        if (savedModel) document.getElementById("api-model").value = savedModel;
        updateApiStatus(true, "AI Parser: Active (Key loaded)");
    }
});

// Sidebar Navigation
function setupNavigation() {
    const navDash = document.getElementById("nav-dash");
    const navApi = document.getElementById("nav-api");
    const navHelp = document.getElementById("nav-help");

    const tabDash = document.getElementById("tab-dashboard");
    const tabApi = document.getElementById("tab-api-settings");
    const tabHelp = document.getElementById("tab-help");

    const navItems = [navDash, navApi, navHelp];
    const tabs = [tabDash, tabApi, tabHelp];

    navItems.forEach((item, index) => {
        item.addEventListener("click", (e) => {
            e.preventDefault();
            navItems.forEach(n => n.classList.remove("active"));
            tabs.forEach(t => t.classList.remove("active"));

            item.classList.add("active");
            tabs[index].classList.add("active");
        });
    });
}

// File Upload Drag & Drop & Select
function setupFileUpload() {
    const dropZone = document.getElementById("drop-zone");
    const fileInput = document.getElementById("file-input");
    const fileInfo = document.getElementById("file-info");
    const fileNameText = document.getElementById("file-name-text");
    const btnRemoveFile = document.getElementById("btn-remove-file");
    const uploadText = dropZone.querySelector(".upload-text");
    const uploadIcon = dropZone.querySelector(".upload-icon");

    // Click triggers file input
    dropZone.addEventListener("click", (e) => {
        if (e.target === fileInput || fileInput.contains(e.target) || e.target === btnRemoveFile) return;
        fileInput.click();
    });

    // Drag-over styling
    ["dragenter", "dragover"].forEach(eventName => {
        dropZone.addEventListener(eventName, (e) => {
            e.preventDefault();
            dropZone.classList.add("drag-over");
        }, false);
    });

    ["dragleave", "drop"].forEach(eventName => {
        dropZone.addEventListener(eventName, (e) => {
            e.preventDefault();
            dropZone.classList.remove("drag-over");
        }, false);
    });

    // File Drop Handler
    dropZone.addEventListener("drop", (e) => {
        const dt = e.dataTransfer;
        const files = dt.files;
        if (files.length) {
            fileInput.files = files;
            handleFileSelection(files[0]);
        }
    });

    // File Input Select Handler
    fileInput.addEventListener("change", (e) => {
        if (e.target.files.length) {
            handleFileSelection(e.target.files[0]);
        }
    });

    // Remove file
    btnRemoveFile.addEventListener("click", (e) => {
        e.stopPropagation();
        fileInput.value = "";
        fileInfo.classList.add("hidden");
        uploadText.classList.remove("hidden");
        uploadIcon.classList.remove("hidden");
        resetExcelState();
    });
}

function resetExcelState() {
    state.excelData = [];
    state.excelHeaders = [];
    state.originalRows = [];
    state.fileName = "";
    state.workbook = null;
    state.sheetName = "";
    state.mergedData = [];
    state.changedCells = {};
    state.newStudents = [];
    
    document.getElementById("sheet-select-container").classList.add("hidden");
    document.getElementById("mapping-list-container").innerHTML = `
        <div class="empty-state-small">
            <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 2v20M17 5H9.5a3.5 3.5 0 0 0 0 7h5a3.5 3.5 0 0 1 0 7H6"/></svg>
            <p>Upload an Excel sheet to view and configure column mapping.</p>
        </div>
    `;
    updateStatus("Ready", "idle");
    hidePreviewTable();
}

// Read Excel file
function handleFileSelection(file) {
    state.fileName = file.name;
    const reader = new FileReader();
    
    updateStatus("Reading file...", "processing");
    
    reader.onload = (e) => {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array', cellDates: true, cellNF: true, cellText: false });
            state.workbook = workbook;
            
            // Show sheet select if multiple sheets exist
            const sheets = workbook.SheetNames;
            const sheetSelectContainer = document.getElementById("sheet-select-container");
            const sheetSelect = document.getElementById("sheet-select");
            
            sheetSelect.innerHTML = "";
            sheets.forEach(name => {
                const opt = document.createElement("option");
                opt.value = name;
                opt.textContent = name;
                sheetSelect.appendChild(opt);
            });
            
            if (sheets.length > 1) {
                sheetSelectContainer.classList.remove("hidden");
            } else {
                sheetSelectContainer.classList.add("hidden");
            }
            
            loadSheetData(sheets[0]);
            
            // Update File Details UI
            document.getElementById("file-name-text").textContent = file.name;
            document.getElementById("file-info").classList.remove("hidden");
            document.querySelector(".upload-text").classList.add("hidden");
            document.querySelector(".upload-icon").classList.add("hidden");
            
            updateStatus("Excel loaded successfully", "success");
        } catch (err) {
            console.error(err);
            alert("Error reading Excel file. Make sure it is a valid .xlsx, .xls or .csv file.");
            resetExcelState();
        }
    };
    
    reader.readAsArrayBuffer(file);
}

// Load spreadsheet data from the selected worksheet
function loadSheetData(sheetName) {
    state.sheetName = sheetName;
    const sheet = state.workbook.Sheets[sheetName];
    
    // Read raw data sheet as a 2D array [ [row1_col1, row1_col2], [row2_col1, ...] ]
    const rawData = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });
    
    if (rawData.length === 0) {
        alert("The selected sheet is empty.");
        return;
    }
    
    // Find the header row (first non-empty row)
    let headerRowIdx = 0;
    for (let i = 0; i < rawData.length; i++) {
        if (rawData[i].some(cell => cell !== "")) {
            headerRowIdx = i;
            break;
        }
    }
    
    state.excelHeaders = rawData[headerRowIdx].map(h => String(h).trim());
    state.originalRows = rawData.slice(headerRowIdx + 1);
    
    // Strip trailing empty rows/columns
    state.originalRows = state.originalRows.filter(row => row.some(cell => cell !== ""));
    
    // Construct base excelData including headers as row 0
    state.excelData = [state.excelHeaders, ...state.originalRows];
    state.currentRows = state.originalRows.map(row => [...row]);
    state.changedCells = {};
    state.newStudents = [];
    
    // Perform auto mapping
    autoMapColumns();
}

// Automatically match WhatsApp Fields to Excel Column Headers
function autoMapColumns() {
    state.mappedColumns = {};
    
    const headersLower = state.excelHeaders.map(h => h.toLowerCase());
    
    WHATSAPP_FIELDS.forEach(field => {
        let bestIdx = -1;
        
        // Custom mapping rules based on typical keywords
        if (field.key === "name") {
            bestIdx = headersLower.findIndex(h => h.includes("student name") || h.includes("student's name") || (h.includes("name") && !h.includes("father") && !h.includes("mother")));
        } else if (field.key === "classSec") {
            bestIdx = headersLower.findIndex(h => h.includes("class") || h.includes("section") || h.includes("sec"));
        } else if (field.key === "motherName") {
            bestIdx = headersLower.findIndex(h => h.includes("mother") && h.includes("name") || h.includes("mother nam"));
        } else if (field.key === "admissionNum") {
            bestIdx = headersLower.findIndex(h => h.includes("admission") || h.includes("adm"));
        } else if (field.key === "rollNum") {
            bestIdx = headersLower.findIndex(h => h.includes("roll"));
        } else if (field.key === "house") {
            bestIdx = headersLower.findIndex(h => h.includes("house"));
        } else if (field.key === "transport") {
            bestIdx = headersLower.findIndex(h => h.includes("transport"));
        } else if (field.key === "pickupRoute") {
            bestIdx = headersLower.findIndex(h => h.includes("pick-up") || h.includes("pickup") || h.includes("pick up"));
        } else if (field.key === "dropoffRoute") {
            bestIdx = headersLower.findIndex(h => h.includes("drop-off") || h.includes("dropoff") || h.includes("drop off"));
        } else if (field.key === "bloodGroup") {
            bestIdx = headersLower.findIndex(h => h.includes("blood") || h.includes("bg"));
        } else if (field.key === "dob") {
            bestIdx = headersLower.findIndex(h => h.includes("dob") || h.includes("birth") || h.includes("date of bi"));
        } else if (field.key === "aadhaarNum") {
            bestIdx = headersLower.findIndex(h => h.includes("aadhaar") || h.includes("aadhar") || h.includes("adhar"));
        } else if (field.key === "apaar") {
            bestIdx = headersLower.findIndex(h => h.includes("apaar"));
        } else if (field.key === "pen") {
            bestIdx = headersLower.findIndex(h => h.includes("permanent education") || h.includes("pen") || h.includes("permanent"));
        } else if (field.key === "address") {
            bestIdx = headersLower.findIndex(h => h.includes("address") || h.includes("add"));
        } else if (field.key === "fatherWhatsapp") {
            bestIdx = headersLower.findIndex(h => h.includes("father") && (h.includes("whatsapp") || h.includes("phone") || h.includes("no") || h.includes("nu")));
        } else if (field.key === "motherWhatsapp") {
            bestIdx = headersLower.findIndex(h => h.includes("mother") && (h.includes("whatsapp") || h.includes("phone") || h.includes("no") || h.includes("nu")));
        } else if (field.key === "primaryWhatsapp") {
            bestIdx = headersLower.findIndex(h => h.includes("primary") || (h.includes("whatsapp") && !h.includes("father") && !h.includes("mother")));
        }
        
        // Fallback: Check exact match or clean matches
        if (bestIdx === -1) {
            bestIdx = headersLower.findIndex(h => h === field.key.toLowerCase());
        }
        
        if (bestIdx !== -1) {
            state.mappedColumns[field.key] = bestIdx;
        }
    });
    
    renderMappingPanel();
}

// Render mapping interface in Step 2
function renderMappingPanel() {
    const container = document.getElementById("mapping-list-container");
    container.innerHTML = "";
    
    WHATSAPP_FIELDS.forEach(field => {
        const row = document.createElement("div");
        row.className = "mapping-row";
        
        // Source Field label
        const sourceDiv = document.createElement("div");
        sourceDiv.className = "mapping-source";
        sourceDiv.innerHTML = `<span class="field-icon">${field.icon}</span> ${field.label}`;
        
        // Arrow icon
        const arrowDiv = document.createElement("div");
        arrowDiv.className = "mapping-arrow";
        arrowDiv.innerHTML = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><line x1="5" y1="12" x2="19" y2="12"/><polyline points="12 5 19 12 12 19"/></svg>`;
        
        // Target Dropdown selector
        const targetDiv = document.createElement("div");
        targetDiv.className = "mapping-target";
        
        const select = document.createElement("select");
        select.className = "form-control form-control-sm";
        select.dataset.field = field.key;
        
        // Add "Ignore / Don't Extract" option
        const optIgnore = document.createElement("option");
        optIgnore.value = "-1";
        optIgnore.textContent = "❌ Skip this field";
        select.appendChild(optIgnore);
        
        // Add Excel headers options
        state.excelHeaders.forEach((header, idx) => {
            const opt = document.createElement("option");
            opt.value = idx;
            opt.textContent = `${idx + 1}. ${header}`;
            
            // Auto select mapped column
            if (state.mappedColumns[field.key] === idx) {
                opt.selected = true;
            }
            
            select.appendChild(opt);
        });
        
        // Listen to changes in mapping
        select.addEventListener("change", (e) => {
            const mappedIdx = parseInt(e.target.value);
            if (mappedIdx === -1) {
                delete state.mappedColumns[field.key];
            } else {
                state.mappedColumns[field.key] = mappedIdx;
            }
        });
        
        targetDiv.appendChild(select);
        row.appendChild(sourceDiv);
        row.appendChild(arrowDiv);
        row.appendChild(targetDiv);
        
        container.appendChild(row);
    });
}

// API Configuration Settings
function setupSettings() {
    const btnSaveKey = document.getElementById("btn-save-key");
    const btnTestKey = document.getElementById("btn-test-key");
    const btnToggleKey = document.getElementById("btn-toggle-key");
    const apiKeyInput = document.getElementById("api-key");
    const apiModelSelect = document.getElementById("api-model");
    
    // Toggle key visibility
    btnToggleKey.addEventListener("click", () => {
        if (apiKeyInput.type === "password") {
            apiKeyInput.type = "text";
            btnToggleKey.textContent = "Hide";
        } else {
            apiKeyInput.type = "password";
            btnToggleKey.textContent = "Show";
        }
    });

    // Save key locally
    btnSaveKey.addEventListener("click", () => {
        const key = apiKeyInput.value.trim();
        const model = apiModelSelect.value;
        if (key) {
            localStorage.setItem("gemini_api_key", key);
            localStorage.setItem("gemini_api_model", model);
            updateApiStatus(true, "AI Parser: Active (Key saved)");
            alert("Settings saved successfully.");
        } else {
            localStorage.removeItem("gemini_api_key");
            localStorage.removeItem("gemini_api_model");
            updateApiStatus(false, "AI Parser: Inactive (Key removed)");
            alert("API key removed.");
        }
    });

    // Test API Key validity
    btnTestKey.addEventListener("click", async () => {
        const key = apiKeyInput.value.trim();
        const model = apiModelSelect.value;
        if (!key) {
            alert("Please enter a Gemini API Key first.");
            return;
        }
        
        btnTestKey.textContent = "Testing...";
        btnTestKey.disabled = true;
        
        try {
            const response = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${key}`, {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({
                    contents: [{ parts: [{ text: "Hello! Respond with just the word 'SUCCESS' in uppercase." }] }]
                })
            });
            
            const data = await response.json();
            if (response.ok && data.candidates?.[0]?.content?.parts?.[0]?.text?.includes("SUCCESS")) {
                updateApiStatus(true, "AI Parser: Connection Successful!");
                alert("Connection successful! The API Key is valid.");
            } else {
                throw new Error(data.error?.message || "Invalid response format.");
            }
        } catch (err) {
            console.error(err);
            updateApiStatus(false, "AI Parser: Test Connection Failed", true);
            alert(`API key test failed: ${err.message}`);
        } finally {
            btnTestKey.textContent = "Test Key";
            btnTestKey.disabled = false;
        }
    });
}

function updateApiStatus(isActive, message, isError = false) {
    const dot = document.getElementById("api-indicator");
    const text = document.getElementById("api-status-text");
    
    dot.className = "indicator-dot";
    if (isActive) {
        dot.classList.add("status-active");
    } else if (isError) {
        dot.classList.add("status-error");
    } else {
        dot.classList.add("status-inactive");
    }
    
    text.textContent = message;
}

// Setup core event handlers for dashboard
function setupEventListeners() {
    const btnParse = document.getElementById("btn-parse");
    const btnExport = document.getElementById("btn-export");
    const btnDemo = document.getElementById("btn-demo");
    const sheetSelect = document.getElementById("sheet-select");
    const tableSearch = document.getElementById("table-search");
    const tableFilterStatus = document.getElementById("table-filter-status");
    const textInput = document.getElementById("text-input");
    const textLength = document.getElementById("text-length-indicator");

    // WhatsApp text area counter
    textInput.addEventListener("input", () => {
        textLength.textContent = `${textInput.value.length} characters`;
    });

    // Sheet selection change
    sheetSelect.addEventListener("change", () => {
        if (state.workbook) {
            updateStatus(`Loading sheet "${sheetSelect.value}"`, "processing");
            loadSheetData(sheetSelect.value);
            updateStatus("Sheet changed successfully", "success");
        }
    });

    // Extracted / parsed button action
    btnParse.addEventListener("click", async () => {
        const text = textInput.value.trim();
        if (!text) {
            alert("Please paste the WhatsApp messages in the input box first.");
            return;
        }
        
        if (state.excelData.length === 0) {
            alert("Please upload a class Excel file template first (or click 'Try Demo Data' to load mock files).");
            return;
        }
        
        updateStatus("Extracting fields...", "processing");
        btnParse.disabled = true;
        btnParse.textContent = "Extracting...";
        
        try {
            const parserType = document.querySelector('input[name="parser-type"]:checked').value;
            
            if (parserType === 'ai') {
                const apiKey = localStorage.getItem("gemini_api_key");
                const apiModel = localStorage.getItem("gemini_api_model") || "gemini-1.5-flash";
                if (!apiKey) {
                    throw new Error("Gemini API key is not configured. Please paste your key in the 'AI Settings' tab or choose 'Smart Heuristics' option.");
                }
                
                state.parsedStudents = await parseWithGeminiAI(text, apiKey, apiModel);
            } else {
                state.parsedStudents = parseHeuristicsLocal(text);
            }
            
            if (state.parsedStudents.length === 0) {
                throw new Error("No student details could be parsed. Check your text format.");
            }
            
            // Match parsed details against Excel rows
            mergeParsedData();
            
            // Redraw Review table
            renderPreviewTable();
            showPreviewTable();
            
            updateStatus(`Extracted & merged ${state.parsedStudents.length} student profiles`, "success");
        } catch (err) {
            console.error(err);
            alert(`Extraction error: ${err.message}`);
            updateStatus("Extraction failed", "idle");
        } finally {
            btnParse.disabled = false;
            btnParse.textContent = "Extract & Match Data";
        }
    });

    // Export Updated Excel sheet
    btnExport.addEventListener("click", () => {
        if (state.mergedData.length === 0) {
            alert("Nothing to export. Perform extraction first.");
            return;
        }
        exportExcel();
    });

    // Load Demo Data Action
    btnDemo.addEventListener("click", () => {
        loadDemoData();
    });

    // Filter Review Table
    tableSearch.addEventListener("input", filterTable);
    tableFilterStatus.addEventListener("change", filterTable);

    // Reset grid back to original sheet values
    const btnResetGrid = document.getElementById("btn-reset-grid");
    if (btnResetGrid) {
        btnResetGrid.addEventListener("click", () => {
            if (state.originalRows.length === 0) {
                alert("No Excel data loaded to reset.");
                return;
            }
            if (confirm("Are you sure you want to revert all changes? This will restore the table to the original Excel file data.")) {
                state.currentRows = state.originalRows.map(row => [...row]);
                state.changedCells = {};
                state.newStudents = [];
                state.mergedData = [state.excelHeaders, ...state.currentRows];
                renderPreviewTable();
                updateStatus("Table changes reverted", "success");
            }
        });
    }
}

// Local Heuristics Text Parser
function parseHeuristicsLocal(text) {
    // Standardize newlines
    let normalized = text.replace(/\r\n/g, "\n").replace(/\r/g, "\n");
    
    // Split by blocks. E.g. double newline (blank line between messages)
    let blocks = normalized.split(/\n\s*\n+/);
    
    // If only one block is found, check if there are numbered lists (e.g. "1.", "2.") and split them
    if (blocks.length <= 1) {
        const numberedPattern = /(?:\n|^)(?=\d+[\.\)\s\-]+[A-Za-z])/;
        if (numberedPattern.test(normalized)) {
            blocks = normalized.split(numberedPattern).filter(b => b.trim());
        }
    }
    
    const results = [];
    
    // Define ordered regex patterns from most specific to least specific
    const patterns = [
        { key: "pickupRoute", regex: /(?:pick-up|pickup|pick\s*up).*[:\-–—]\s*(.+)/i },
        { key: "dropoffRoute", regex: /(?:drop-off|dropoff|drop\s*off).*[:\-–—]\s*(.+)/i },
        { key: "fatherPrice", regex: /(?:father\s*whatsapp|father\s*no|father\s*phone|father\s*mobile|father\s*contact|father's\s*whatsapp|father\s*whatsapp\s*nu|father's\s*no).*[:\-–—]\s*(.+)/i },
        { key: "motherWhatsapp", regex: /(?:mother\s*whatsapp|mother\s*no|mother\s*phone|mother\s*mobile|mother\s*contact|mother's\s*whatsapp|mother\s*whatsapp\s*nu|mother's\s*no).*[:\-–—]\s*(.+)/i },
        { key: "primaryWhatsapp", regex: /(?:primary\s*whatsapp|primary\s*whats|primary\s*no|primary\s*phone|primary\s*contact|whatsapp|phone|mobile|contact|primary\s*whats).*[:\-–—]\s*(.+)/i },
        { key: "motherName", regex: /(?:mother\s*name|mother|mom|m\.name|mrs).*[:\-–—]\s*(.+)/i },
        { key: "classSec", regex: /(?:class|sec|section|std).*[:\-–—]\s*(.+)/i },
        { key: "house", regex: /house.*[:\-–—]\s*(.+)/i },
        { key: "transport", regex: /(?:transport|bus|transport\s*availed).*[:\-–—]\s*(.+)/i },
        { key: "bloodGroup", regex: /(?:blood\s*group|blood|bg).*[:\-–—]\s*(.+)/i },
        { key: "dob", regex: /(?:dob|date\s+of\s+birth|birth\s+date|birth|date\s+of\s+bi).*[:\-–—]\s*(.+)/i },
        { key: "aadhaarNum", regex: /(?:aadhaar|adhaar|adhar|aadhar).*[:\-–—]\s*(.+)/i },
        { key: "apaar", regex: /apaar.*[:\-–—]\s*(.+)/i },
        { key: "pen", regex: /(?:permanent\s*education|pen|permanent\s*education\s*numbe).*[:\-–—]\s*(.+)/i },
        { key: "address", regex: /(?:address|add).*[:\-–—]\s*(.+)/i },
        { key: "name", regex: /^(?:student\s+)?name.*[:\-–—]\s*(.+)/i }
    ];
    
    // Correct the key name mapping for father
    patterns.forEach(p => {
        if (p.key === "fatherPrice") p.key = "fatherWhatsapp";
    });

    blocks.forEach(block => {
        block = block.trim();
        if (!block) return;
        
        const lines = block.split("\n").map(l => l.trim()).filter(l => l);
        if (lines.length === 0) return;
        
        const student = {};
        let nameFound = false;
        
        // Clean and parse lines
        const cleanedLines = lines.map(line => {
            // Strip leading bullet points (- or * or •) and list numbers (1. or 2) but keep date structures intact
            return line.replace(/^(?:[\-\*\•\s\+]+|\d+[\.\)\s]+)/, '').trim();
        }).filter(l => l);
        
        // 1. Scan for explicit 'Name:' label in cleaned lines
        for (let cleanLine of cleanedLines) {
            const nameMatch = cleanLine.match(/^(?:student\s+)?name.*[:\-–—]\s*(.+)/i);
            if (nameMatch) {
                student.name = nameMatch[1].trim();
                nameFound = true;
                break;
            }
        }
        
        // 2. Loop through cleaned lines to match all other fields
        for (let i = 0; i < cleanedLines.length; i++) {
            const cleanLine = cleanedLines[i];
            
            // Treat first line as Name if no explicit label matches and it does not contain a separator
            if (!nameFound && i === 0) {
                if (!cleanLine.includes(':') && !cleanLine.includes('-') && !cleanLine.includes('—') && cleanLine.length < 50) {
                    // Make sure it doesn't match standard greetings
                    if (!/^(hi|hello|respected|dear|class|student|details)/i.test(cleanLine)) {
                        student.name = cleanLine;
                        nameFound = true;
                        continue;
                    }
                }
            }
            
            // Evaluate patterns and break on first match to avoid double matches
            for (let p of patterns) {
                if (p.key === 'name') continue; // Handled explicitly or via general name match
                
                const match = cleanLine.match(p.regex);
                if (match) {
                    student[p.key] = match[1].trim();
                    break; // Move to next line
                }
            }
        }
        
        // Add to result if we resolved a student name
        if (student.name) {
            results.push(student);
        }
    });
    
    return results;
}

// Call Gemini API to extract details from chaotic/natural language text
async function parseWithGeminiAI(text, apiKey, model) {
    const prompt = `You are a helper parsing assistant for a school teacher.
You will be given a block of copy-pasted WhatsApp messages from students/parents providing information.
Parse these messages and extract their information into a strict JSON array of objects.

Use the following property keys for the objects (use empty string "" if a field is not present in the message):
- name (Student's Full Name)
- classSec (Class and Section e.g. VII-C)
- motherName (Mother's Name)
- admissionNum (Admission Number / Admission ID)
- rollNum (Roll Number)
- house (School House e.g. JUPITER, MERCURY, VENUS, NEPTUNE)
- transport (Transport Availed - Yes or No)
- pickupRoute (Pick-up Route)
- dropoffRoute (Drop-off Route)
- bloodGroup (Blood Group e.g. O+, AB+, A-)
- dob (Date of Birth)
- aadhaarNum (Aadhaar Card Number)
- apaar (APAAR ID)
- pen (Permanent Education Number)
- address (Home Address)
- fatherWhatsapp (Father's WhatsApp Contact Number)
- motherWhatsapp (Mother's WhatsApp Contact Number)
- primaryWhatsapp (Primary WhatsApp or General Contact Number)

IMPORTANT: Do not make up or guess any information. If a field is not clearly specified in the text block, set it to "".

Input WhatsApp text to parse:
"""
${text}
"""`;

    const url = `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${apiKey}`;
    
    const response = await fetch(url, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
            contents: [{ parts: [{ text: prompt }] }],
            generationConfig: {
                responseMimeType: "application/json"
            }
        })
    });
    
    const data = await response.json();
    if (!response.ok) {
        throw new Error(data.error?.message || "Failed to contact Gemini API.");
    }
    
    const outputText = data.candidates?.[0]?.content?.parts?.[0]?.text;
    if (!outputText) {
        throw new Error("No response content from Gemini.");
    }
    
    // Parse the returned JSON
    try {
        const parsed = JSON.parse(outputText);
        return Array.isArray(parsed) ? parsed : [parsed];
    } catch (e) {
        console.error("JSON parse error on AI response: ", outputText);
        throw new Error("AI did not return valid JSON list. Try again or check settings.");
    }
}

// Levenshtein distance string similarity calculation
function levenshteinDistance(a, b) {
    a = a.toLowerCase().replace(/[^a-z0-9]/g, '');
    b = b.toLowerCase().replace(/[^a-z0-9]/g, '');
    
    if (a.length === 0) return b.length;
    if (b.length === 0) return a.length;
    
    const matrix = [];
    
    for (let i = 0; i <= b.length; i++) {
        matrix[i] = [i];
    }
    for (let j = 0; j <= a.length; j++) {
        matrix[0][j] = j;
    }
    
    for (let i = 1; i <= b.length; i++) {
        for (let j = 1; j <= a.length; j++) {
            if (b.charAt(i - 1) === a.charAt(j - 1)) {
                matrix[i][j] = matrix[i - 1][j - 1];
            } else {
                matrix[i][j] = Math.min(
                    matrix[i - 1][j - 1] + 1, // substitution
                    matrix[i][j - 1] + 1,     // insertion
                    matrix[i - 1][j] + 1      // deletion
                );
            }
        }
    }
    return matrix[b.length][a.length];
}

// Match parsed WhatsApp names against Excel rows
function matchStudentByName(parsedName, excelRows, nameColIdx) {
    if (!parsedName || nameColIdx === undefined) return null;
    
    let bestMatchIdx = -1;
    let highestScore = 0;
    
    const cleanPasted = parsedName.toLowerCase().trim().replace(/[^a-z0-9]/g, ' ');
    const partsPasted = cleanPasted.split(/\s+/).filter(x => x);
    
    excelRows.forEach((row, rowIdx) => {
        const excelName = String(row[nameColIdx] || "").trim();
        if (!excelName) return;
        
        const cleanExcel = excelName.toLowerCase().trim().replace(/[^a-z0-9]/g, ' ');
        const partsExcel = cleanExcel.split(/\s+/).filter(x => x);
        
        // 1. Exact string matches
        if (cleanPasted === cleanExcel) {
            highestScore = 1.0;
            bestMatchIdx = rowIdx;
            return;
        }
        
        // 2. Part Match calculation (e.g. "Aarav S" -> "Aarav Singh")
        let partMatchCount = 0;
        partsPasted.forEach(part => {
            if (partsExcel.includes(part) || partsExcel.some(ep => ep.startsWith(part) || part.startsWith(ep))) {
                partMatchCount++;
            }
        });
        
        let subScore = 0;
        if (partsPasted.length > 0) {
            subScore = partMatchCount / Math.max(partsPasted.length, partsExcel.length);
        }
        
        // 3. Levenshtein calculation
        const maxLen = Math.max(cleanPasted.length, cleanExcel.length);
        const dist = levenshteinDistance(cleanPasted, cleanExcel);
        const levScore = maxLen > 0 ? (1 - dist / maxLen) : 0;
        
        // Overall match score
        const score = Math.max(subScore, levScore);
        
        if (score > highestScore) {
            highestScore = score;
            bestMatchIdx = rowIdx;
        }
    });
    
    // Require at least 55% match confidence
    if (highestScore >= 0.55 && bestMatchIdx !== -1) {
        return {
            rowIdx: bestMatchIdx,
            excelName: excelRows[bestMatchIdx][nameColIdx],
            score: highestScore,
            isFuzzy: highestScore < 0.95
        };
    }
    
    return null;
}

// Core Merge logic: Map extracted fields onto Excel structure
function mergeParsedData() {
    if (!state.currentRows || state.currentRows.length === 0) {
        state.currentRows = state.originalRows.map(row => [...row]);
    }
    
    const headers = [...state.excelHeaders];
    const nameColIdx = state.mappedColumns["name"];
    if (nameColIdx === undefined) {
        alert("Warning: Student Name column is not mapped in step 2. Matching names will fail.");
        return;
    }
    
    state.newStudents = [];
    
    state.parsedStudents.forEach(parsed => {
        // Find best match by Name in existing active current rows (including previously added ones)
        const matchResult = matchStudentByName(parsed.name, state.currentRows, nameColIdx);
        
        if (matchResult) {
            const rowIdx = matchResult.rowIdx;
            
            // Merge fields
            WHATSAPP_FIELDS.forEach(field => {
                // Skip Name mapping to avoid overwriting database names
                if (field.key === "name") return;
                
                const colIdx = state.mappedColumns[field.key];
                if (colIdx !== undefined && colIdx !== -1) {
                    const parsedVal = parsed[field.key];
                    if (parsedVal !== undefined && parsedVal !== "") {
                        // Check if value changed relative to original rows if it was not added as a new row
                        let baseOldVal = "";
                        if (state.currentRows[rowIdx]._matchStatus !== "new" && state.originalRows[rowIdx]) {
                            baseOldVal = String(state.originalRows[rowIdx][colIdx] || "").trim();
                        }
                        
                        const newVal = String(parsedVal).trim();
                        
                        // Apply update directly to state.currentRows
                        state.currentRows[rowIdx][colIdx] = newVal;
                        
                        // Track changes (rowIdx + 1 offset for header)
                        const changeKey = `${rowIdx + 1}_${colIdx}`;
                        if (baseOldVal !== newVal) {
                            state.changedCells[changeKey] = { oldVal: baseOldVal, newVal };
                        } else {
                            delete state.changedCells[changeKey];
                        }
                    }
                }
            });
            
            // Store matching status
            state.currentRows[rowIdx]._matchStatus = matchResult.isFuzzy ? "fuzzy" : "matched";
            state.currentRows[rowIdx]._pastedName = parsed.name;
        } else {
            // Unmatched name -> Create a new student profile and append directly to active rows
            const newRow = Array(headers.length).fill("");
            
            // Fill in mapped fields
            WHATSAPP_FIELDS.forEach(field => {
                const colIdx = state.mappedColumns[field.key];
                if (colIdx !== undefined && colIdx !== -1) {
                    newRow[colIdx] = parsed[field.key] || "";
                }
            });
            
            newRow._matchStatus = "new";
            newRow._pastedName = parsed.name;
            
            state.currentRows.push(newRow);
            const targetRowIdx = state.currentRows.length - 1;
            
            // Track all cells in this new row as updated
            newRow.forEach((val, colIdx) => {
                if (val !== "") {
                    state.changedCells[`${targetRowIdx + 1}_${colIdx}`] = { oldVal: "", newVal: val };
                }
            });
            
            state.newStudents.push(parsed);
        }
    });
    
    // Assemble final output data grid
    state.mergedData = [headers, ...state.currentRows];
}

// Render the interactive review table
function renderPreviewTable() {
    const table = document.getElementById("preview-table");
    const thead = table.querySelector("thead");
    const tbody = table.querySelector("tbody");
    
    thead.innerHTML = "";
    tbody.innerHTML = "";
    
    if (state.mergedData.length === 0) return;
    
    const headers = state.mergedData[0];
    const dataRows = state.mergedData.slice(1);
    
    // Render Header
    const trHeader = document.createElement("tr");
    
    // Status column header
    const thStatus = document.createElement("th");
    thStatus.textContent = "Status";
    trHeader.appendChild(thStatus);
    
    headers.forEach(h => {
        const th = document.createElement("th");
        th.textContent = h;
        trHeader.appendChild(th);
    });
    thead.appendChild(trHeader);
    
    // Render Rows
    dataRows.forEach((row, rowIdx) => {
        // Adjust for index mapping
        const actualRowIdx = rowIdx + 1; // row 0 is header
        
        const tr = document.createElement("tr");
        tr.dataset.rowIdx = actualRowIdx;
        
        // Match status badge
        const tdStatus = document.createElement("td");
        let badgeHTML = "";
        if (row._matchStatus === "matched") {
            badgeHTML = `<span class="badge badge-info">Matched</span>`;
        } else if (row._matchStatus === "fuzzy") {
            badgeHTML = `<span class="badge badge-info" title="Fuzzy matched from '${row._pastedName}'">Matched (Fuzzy)</span>`;
            tr.title = `Fuzzy matched from original WhatsApp text: "${row._pastedName}"`;
        } else if (row._matchStatus === "new") {
            badgeHTML = `<span class="badge badge-warning">Unmatched / New</span>`;
            tr.classList.add("row-new");
        } else {
            badgeHTML = `<span class="badge badge-secondary">Unchanged</span>`;
        }
        tdStatus.innerHTML = badgeHTML;
        tr.appendChild(tdStatus);
        
        // Data cells
        row.forEach((cellVal, colIdx) => {
            const td = document.createElement("td");
            td.textContent = cellVal !== undefined ? cellVal : "";
            td.dataset.colIdx = colIdx;
            
            // Highlight updated cell
            const changeKey = `${actualRowIdx}_${colIdx}`;
            if (state.changedCells[changeKey]) {
                td.className = "cell-highlight-updated";
                td.title = `Original: "${state.changedCells[changeKey].oldVal}"`;
            }
            
            // Allow cell inline edit
            td.classList.add("editable-cell");
            td.addEventListener("click", (e) => {
                if (e.target.tagName === "INPUT") return;
                makeCellEditable(td, actualRowIdx, colIdx);
            });
            
            tr.appendChild(td);
        });
        
        tbody.appendChild(tr);
    });
    
    updateStatistics();
}

// Inline editing logic for preview table
function makeCellEditable(td, rowIdx, colIdx) {
    const originalText = td.textContent;
    td.textContent = "";
    
    const input = document.createElement("input");
    input.type = "text";
    input.value = originalText;
    input.className = "cell-editing-input";
    
    input.addEventListener("keydown", (e) => {
        if (e.key === "Enter") {
            saveCellEdit(td, input.value, rowIdx, colIdx, originalText);
        } else if (e.key === "Escape") {
            td.textContent = originalText;
        }
    });
    
    // Save on blur
    input.addEventListener("blur", () => {
        saveCellEdit(td, input.value, rowIdx, colIdx, originalText);
    });
    
    td.appendChild(input);
    input.focus();
    input.select();
}

function saveCellEdit(td, newVal, rowIdx, colIdx, oldVal) {
    newVal = newVal.trim();
    td.textContent = newVal;
    
    // Save to mergedData state
    state.mergedData[rowIdx][colIdx] = newVal;
    
    // Track change highlight
    const changeKey = `${rowIdx}_${colIdx}`;
    
    // Determine original val
    // If it's a new row, original value is empty string. Otherwise, pull from original row data.
    let baseOriginalVal = "";
    const row = state.mergedData[rowIdx];
    if (row._matchStatus !== "new") {
        baseOriginalVal = String(state.originalRows[rowIdx - 1][colIdx] || "");
    }
    
    if (newVal !== baseOriginalVal) {
        state.changedCells[changeKey] = { oldVal: baseOriginalVal, newVal };
        td.className = "cell-highlight-updated";
        td.title = `Original: "${baseOriginalVal}"`;
    } else {
        delete state.changedCells[changeKey];
        td.className = "editable-cell";
        td.removeAttribute("title");
    }
}

// Filter the table based on search query or status selection
function filterTable() {
    const query = document.getElementById("table-search").value.toLowerCase();
    const statusFilter = document.getElementById("table-filter-status").value;
    
    const nameColIdx = state.mappedColumns["name"];
    const tbody = document.querySelector("#preview-table tbody");
    const trs = tbody.querySelectorAll("tr");
    
    let visibleCount = 0;
    
    trs.forEach(tr => {
        const rowIdx = parseInt(tr.dataset.rowIdx);
        const rowData = state.mergedData[rowIdx];
        
        const nameVal = nameColIdx !== undefined ? String(rowData[nameColIdx] || "").toLowerCase() : "";
        const matchStatus = rowData._matchStatus || "unchanged";
        
        // Evaluate text search filter
        let matchesSearch = nameVal.includes(query);
        if (!matchesSearch) {
            // Also check other cells in the row for the query
            matchesSearch = rowData.some(cell => String(cell).toLowerCase().includes(query));
        }
        
        // Evaluate status filter
        let matchesStatus = true;
        if (statusFilter === "updated") {
            matchesStatus = (matchStatus === "matched" || matchStatus === "fuzzy" || matchStatus === "new");
        } else if (statusFilter === "new") {
            matchesStatus = (matchStatus === "new");
        } else if (statusFilter === "unchanged") {
            matchesStatus = (matchStatus === "unchanged");
        }
        
        if (matchesSearch && matchesStatus) {
            tr.style.display = "";
            visibleCount++;
        } else {
            tr.style.display = "none";
        }
    });
    
    document.getElementById("stats-text").textContent = `Showing ${visibleCount} of ${state.mergedData.length - 1} students.`;
}

function updateStatistics() {
    const totalCount = state.mergedData.length - 1;
    let updatedCount = 0;
    let newCount = state.newStudents.length;
    
    state.mergedData.slice(1).forEach(row => {
        if (row._matchStatus === "matched" || row._matchStatus === "fuzzy") {
            updatedCount++;
        }
    });
    
    document.getElementById("stats-text").textContent = `Showing all ${totalCount} students. Matches updated: ${updatedCount}. New profiles appended: ${newCount}.`;
}

// Show/Hide Preview Panel
function showPreviewTable() {
    document.getElementById("section-preview").style.display = "block";
    document.getElementById("section-empty-preview").style.display = "none";
}

function hidePreviewTable() {
    document.getElementById("section-preview").style.display = "none";
    document.getElementById("section-empty-preview").style.display = "flex";
}

function updateStatus(text, statusClass) {
    const el = document.getElementById("app-status");
    el.textContent = text;
    el.className = `status-indicator ${statusClass}`;
}

// Generate and export updated Excel file
function exportExcel() {
    updateStatus("Generating file...", "processing");
    
    try {
        // Strip out private matching properties from objects in sheet
        const sheetData = state.mergedData.map(row => {
            const cleanRow = [...row];
            // SheetJS can export pure arrays without metadata props
            return cleanRow;
        });
        
        const wb = XLSX.utils.book_new();
        const ws = XLSX.utils.aoa_to_sheet(sheetData);
        
        // Append to workbook
        const exportSheetName = state.sheetName || "Class List";
        XLSX.utils.book_append_sheet(wb, ws, exportSheetName);
        
        // Download
        const originalBase = state.fileName ? state.fileName.substring(0, state.fileName.lastIndexOf('.')) : "class_updated";
        const saveName = `${originalBase}_updated.xlsx`;
        XLSX.writeFile(wb, saveName);
        
        updateStatus("Excel exported successfully", "success");
        alert(`Successfully generated and downloaded: ${saveName}`);
    } catch (err) {
        console.error(err);
        alert(`Excel export failed: ${err.message}`);
        updateStatus("Export failed", "idle");
    }
}

// Populate sample data for quick demonstration
function loadDemoData() {
    updateStatus("Loading Demo Data...", "processing");
    
    // Simulate Excel sheet columns and records based on the user's uploaded spreadsheet image
    state.excelHeaders = [
        "Student Name", "Class & Sec", "Mother Name", "Admission Num", "Roll Num", 
        "House", "Transport A", "Pick-up Ro", "Drop-off Ro", "Blood Gro", 
        "Date of Bi", "Aadhaar Num", "APAAR", "Permanent Education Numbe", "Address", 
        "Father WhatsApp Nu", "Mother WhatsApp Nu", "Primary Whats"
    ];
    
    state.originalRows = [
        ["Aarav Singh", "VII-C", "Neha Singh", "4797-24", "801", "JUPITER", "Yes", "R-13", "R-13", "O+", "21-02-2014", "310807525420", "", "", "H.No.1032,F-Block, Near Police Station", "8770818304", "", ""],
        ["Aniket Singh", "VII-C", "Priyanka Kushwaha", "4791-24", "802", "JUPITER", "Yes", "R-10", "R-10", "AB+", "01-01-2013", "", "", "", "57, Adarsh Nagar, Narmada Road", "", "9826081726", ""],
        ["Aditi Mishra", "VII-C", "Abhilasha Mishra", "4882-24", "803", "MERCURY", "No", "", "", "A+", "11-09-2013", "233723942882", "", "", "Duplex No.83, Ekta Township, Tilhari", "9425808688", "", ""],
        ["Amrita Gupta", "VII-C", "Rajni Gupta", "4884-24", "804", "JUPITER", "No", "", "", "", "31-05-2014", "511905117818", "", "", "Ram Nagar, Near Water Tank", "9893758557", "", ""],
        ["Anshuma Chaturvedi", "VII-C", "Aarti Chaturvedi", "5338-25", "805", "JUPITER", "No", "", "", "", "03-01-2014", "468864784128", "", "", "Sardar Patel Ward No. 16, Shahdol", "7772004841", "", ""],
        ["Aradhya Raiwar", "VII-C", "Pallavi Raiwar", "3546-18", "806", "VENUS", "Yes", "R-18", "R-18", "", "03-02-2013", "562170751621", "", "", "1450/253, Siddhababa", "9425357261", "", ""],
        ["Arpita Gupta", "VII-C", "Rajni Gupta", "4885-24", "807", "NEPTUNE", "No", "", "", "", "31-05-2014", "501334209809", "", "", "Ram Nagar, Near Water Tank", "9893758557", "", ""],
        ["Arvind Jaiswal", "VII-C", "Poonam Jaiswal", "3448-18", "808", "VENUS", "Yes", "R-10", "R-10", "", "28-11-2012", "380855228562", "", "", "Plot No.151,Kritika Blosso,Narmada", "9424014104", "", ""],
        ["Atharva Mohite", "VII-C", "Aditi Mohite", "5173-25", "809", "MERCURY", "No", "", "", "", "15-12-2012", "452411236580", "", "", "Room No.20516,Cobra M.S.", "9311173001", "", ""]
    ];
    
    state.excelData = [state.excelHeaders, ...state.originalRows];
    state.currentRows = state.originalRows.map(row => [...row]);
    state.changedCells = {};
    state.newStudents = [];
    state.fileName = "VII-C_Class_Directory.xlsx";
    state.sheetName = "VII-C";
    
    // Auto-map headers
    autoMapColumns();
    
    // Set file selector mockup UI
    document.getElementById("file-name-text").textContent = state.fileName;
    document.getElementById("file-info").classList.remove("hidden");
    document.querySelector(".upload-text").classList.add("hidden");
    document.querySelector(".upload-icon").classList.add("hidden");
    
    // WhatsApp copy-pasted details simulator
    const demoWhatsAppText = `Respected Ma'am,
Details of Aarav S (Roll no 801):
Mother Name: Neha Singh
Blood Group: O-
Primary WhatsApp: 8770818304
Address: H.No.1032, F-Block, Police Cantt Line

Hello Ma'am, here is the details of my child:
Name: Aniket Singh
Roll: 802
Aadhaar Number: 554433221100
Primary WhatsApp: 9826081726
Date of Birth: 01-01-2013

Aditi Mishra (Roll 803)
APAAR ID: 987654321012
School House: MERCURY
Blood Group: AB+

Amrita Gupta, roll 804
Date of Birth: 31-05-2014
Aadhaar Num: 511905117818
Address: Ram Nagar Near Hanuman Mandir, Sector 2, Shahdol

Arvind Jaiswal
Blood Group: B+
Transport Route: R-10

New Student Admission details (not yet in Excel sheet):
Name: Rohan Sharma
Class & Sec: VII-C
Mother Name: Kavita Sharma
Admission Num: 5590-26
Roll Num: 810
House: VENUS
Date of Birth: 12-10-2013
Aadhaar Num: 998877665544
Address: 12, Vijay Nagar, Jabalpur
Primary WhatsApp: 9008887776
`;
    
    document.getElementById("text-input").value = demoWhatsAppText;
    document.getElementById("text-length-indicator").textContent = `${demoWhatsAppText.length} characters`;
    
    updateStatus("Demo Data Loaded successfully. Click 'Extract & Match Data' to see it merge!", "success");
    
    // Reset preview
    hidePreviewTable();
}
