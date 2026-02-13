document.addEventListener('DOMContentLoaded', () => {
    const dropZone = document.getElementById('drop-zone');
    const fileInput = document.getElementById('file-input');
    const uploadCard = document.querySelector('.upload-card');
    const statusCard = document.getElementById('status-card');
    const resultCard = document.getElementById('result-card');
    const errorCard = document.getElementById('error-card');
    const progressBar = document.getElementById('progress-bar');
    const statusMessage = document.getElementById('status-message');
    const downloadBtn = document.getElementById('download-btn');
    const resultSummary = document.getElementById('result-summary');

    let processedWorkbook = null;

    // Drag and Drop Events
    dropZone.addEventListener('dragover', (e) => {
        e.preventDefault();
        dropZone.classList.add('dragover');
    });

    dropZone.addEventListener('dragleave', () => {
        dropZone.classList.remove('dragover');
    });

    dropZone.addEventListener('drop', (e) => {
        e.preventDefault();
        dropZone.classList.remove('dragover');
        const files = e.dataTransfer.files;
        if (files.length > 0) {
            handleFile(files[0]);
        }
    });

    fileInput.addEventListener('change', (e) => {
        if (e.target.files.length > 0) {
            handleFile(e.target.files[0]);
        }
    });

    function handleFile(file) {
        uploadCard.classList.add('hidden');
        statusCard.classList.remove('hidden');
        statusMessage.textContent = `Reading ${file.name}...`;
        progressBar.style.width = '10%';

        const reader = new FileReader();
        reader.onload = (e) => {
            try {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                processWorkbook(workbook);
            } catch (err) {
                showError("Failed to read the Excel file. Please ensure it is a valid format.");
                console.error(err);
            }
        };
        reader.onerror = () => {
            showError("Error reading the file.");
        };
        reader.readAsArrayBuffer(file);
    }

    function processWorkbook(workbook) {
        statusMessage.textContent = "Processing records...";
        progressBar.style.width = '40%';

        // Get thresholds and enabled status
        const config = {
            name: { threshold: parseInt(document.getElementById('weight-name').value) || 0, enabled: document.getElementById('check-name').checked },
            fullAddr: { threshold: parseInt(document.getElementById('weight-fulladdr').value) || 0, enabled: document.getElementById('check-fulladdr').checked },
            cleanAddr: { threshold: parseInt(document.getElementById('weight-cleanaddr').value) || 0, enabled: document.getElementById('check-cleanaddr').checked },
            city: { threshold: parseInt(document.getElementById('weight-city').value) || 0, enabled: document.getElementById('check-city').checked },
            postal: { threshold: parseInt(document.getElementById('weight-postal').value) || 0, enabled: document.getElementById('check-postal').checked }
        };

        const enabledFieldCount = Object.values(config).filter(f => f.enabled).length;

        setTimeout(() => {
            try {
                // Assuming first sheet
                const sheetName = workbook.SheetNames[0];
                const worksheet = workbook.Sheets[sheetName];
                const jsonData = XLSX.utils.sheet_to_json(worksheet, { defval: "" });

                const processedData = jsonData.map(row => processRow(row, config));

                // Store globally for AI processing
                window.currentProcessedData = processedData;

                // Create new workbook with filtered columns
                const newWorksheet = XLSX.utils.json_to_sheet(processedData);
                processedWorkbook = XLSX.utils.book_new();
                XLSX.utils.book_append_sheet(processedWorkbook, newWorksheet, "Processed Data");

                // Calculate Stats for Charts
                const matchCount = processedData.filter(r => r.MERGE === 'Yes').length;
                const noMatchCount = processedData.length - matchCount;

                const winnerSource = processedData.filter(r => r.WINNING_S4_ID && r.WINNING_S4_ID === r.SOURCE_S4_ID).length;
                const winnerMatched = processedData.filter(r => r.WINNING_S4_ID && r.WINNING_S4_ID === r.MATCHED_S4_ID).length;
                const noWinner = processedData.length - (winnerSource + winnerMatched);

                progressBar.style.width = '100%';
                setTimeout(() => {
                    statusCard.classList.add('hidden');
                    resultCard.classList.remove('hidden');
                    resultSummary.textContent = `Processed ${processedData.length} records successfully.`;

                    if (enabledFieldCount === 0) {
                        resultSummary.innerHTML += `<br><small style="color: #ef4444;">(Warning: No fields enabled for matching!)</small>`;
                    }

                    // Show AI button if backend is connected
                    if (backendOnline) {
                        aiProcessBtn.classList.remove('hidden');
                    }

                    // Render Charts
                    renderCharts(matchCount, noMatchCount, winnerSource, winnerMatched, noWinner);

                    // Setup download
                    downloadBtn.onclick = () => {
                        XLSX.writeFile(processedWorkbook, "processed_output.xlsx");
                    };
                }, 500);

            } catch (err) {
                showError("Error processing data. Please check the console for details.");
                console.error(err);
            }
        }, 100); // Small delay to allow UI update
    }

    // --- AI & Backend Connection Logic ---
    const aiProcessBtn = document.getElementById('ai-process-btn');
    const aiModal = document.getElementById('ai-modal');
    const aiProgressBar = document.getElementById('ai-progress-bar');
    const aiStatusText = document.getElementById('ai-status-text');
    const aiRowPreview = document.getElementById('ai-row-preview');
    const closeAiModalBtn = document.getElementById('close-ai-modal');
    const backendDot = document.getElementById('backend-dot');
    const backendDisplay = document.getElementById('backend-display');
    const aiConfigControls = document.getElementById('ai-config-controls');
    const aiDescription = document.getElementById('ai-description');


    let backendOnline = false;
    // Determine API URL: Use localhost for local dev (file protocol), otherwise relative path for Vercel
    const API_BASE_URL = (window.location.protocol === 'file:' || window.location.hostname === 'localhost' || window.location.hostname === '127.0.0.1')
        ? 'http://localhost:3000'
        : '';

    async function checkBackendStatus() {
        try {
            const response = await fetch(`${API_BASE_URL}/api/status`);
            if (!response.ok) throw new Error("Offline");

            const data = await response.json();
            backendOnline = true;


            if (backendDot) backendDot.style.background = "#10b981"; // Green
            if (backendDisplay) backendDisplay.innerHTML = `Backend: Online`;
            if (aiDescription) aiDescription.textContent = "AI deep scanning enabled via Node.js backend.";
            if (aiConfigControls) aiConfigControls.classList.remove('hidden');

            // Show AI processing button if data is already processed
            if (!resultCard.classList.contains('hidden')) {
                aiProcessBtn.classList.remove('hidden');
            }
        } catch (err) {
            backendOnline = false;
            if (backendDot) backendDot.style.background = "#ef4444"; // Red
            if (backendDisplay) backendDisplay.innerHTML = `Backend: Offline`;
            if (aiDescription) aiDescription.innerHTML = `<span style="color: #f87171">Please start server.js (npm start) to enable AI.</span>`;
            if (aiConfigControls) aiConfigControls.classList.add('hidden');
            aiProcessBtn.classList.add('hidden');
        }
    }

    // Initial check and periodic polling
    checkBackendStatus();
    setInterval(checkBackendStatus, 5000);

    aiProcessBtn.addEventListener('click', () => {
        if (aiProcessBtn.getAttribute('data-state') === 'done') return;
        if (aiProcessBtn.getAttribute('data-state') === 'processing') return;

        startAIProcessing(window.currentProcessedData);
    });

    async function startAIProcessing(data) {
        if (!data || data.length === 0) return;

        try {
            aiProcessBtn.setAttribute('data-state', 'processing');
            aiProcessBtn.disabled = true;
            aiProcessBtn.style.opacity = '0.5';
            aiModal.classList.remove('hidden');
            if (closeAiModalBtn) closeAiModalBtn.style.display = 'none';

            const modelType = document.getElementById('ai-model-select').value;
            let modelLabel = "Gemini Flash (Latest)";
            if (modelType === 'openai') {
                modelLabel = "ChatGPT (GPT-4o-mini)";
            }

            const total = data.length;
            const CHUNK_SIZE = 1; // Process 1 by 1
            let aiProcessedData = [];

            const aiLogWindow = document.getElementById('ai-log-window');
            if (aiLogWindow) aiLogWindow.innerHTML = '';

            function addLog(message, type = 'info') {
                if (!aiLogWindow) return;
                const entry = document.createElement('div');
                entry.className = `log-entry ${type}`;
                entry.textContent = `[${new Date().toLocaleTimeString()}] ${message}`;
                aiLogWindow.appendChild(entry);
                aiLogWindow.scrollTop = aiLogWindow.scrollHeight;
            }

            for (let i = 0; i < total; i += CHUNK_SIZE) {
                const record = data[i];
                const currentCount = i + 1;

                aiProgressBar.style.width = `${(currentCount / total) * 100}%`;
                aiStatusText.textContent = `Processing record ${currentCount} of ${total} via ${modelLabel}...`;
                if (aiRowPreview) {
                    aiRowPreview.innerHTML = `<div style="color: #818cf8">> Analyzing Record ${currentCount}: ${record.SOURCE_FULLNAME}</div>`;
                }

                addLog(`Sending Record ${currentCount}: ${record.SOURCE_FULLNAME} vs ${record.MATCHED_FULLNAME}`, 'sent');

                try {
                    const response = await fetch(`${API_BASE_URL}/api/ai_verify`, {
                        method: "POST",
                        headers: { "Content-Type": "application/json" },
                        body: JSON.stringify({
                            record: record,
                            model: modelType
                        })
                    });

                    if (!response.ok) {
                        if (response.status === 429) {
                            addLog(`Rate Limit Hit. Waiting 5 seconds...`, 'error');
                            await new Promise(r => setTimeout(r, 5000));
                            i -= CHUNK_SIZE; // Retry
                            continue;
                        }
                        const errData = await response.json();
                        throw new Error(errData.error || "Server error");
                    }

                    const aiResult = await response.json();
                    const resultRecord = aiResult.record || aiResult;

                    addLog(`Result: Match=${resultRecord.AI_VERIFIED} (${resultRecord.AI_CONFIDENCE})`, 'received');
                    aiProcessedData.push(resultRecord);

                    // Small delay
                    await new Promise(r => setTimeout(r, 500));

                } catch (err) {
                    console.error("Error processing record:", err);
                    addLog(`Error: ${err.message}`, 'error');
                    aiProcessedData.push({
                        ...record,
                        AI_VERIFIED: "Error",
                        AI_REASONING: err.message
                    });
                }
            }

            // Finalizing
            aiProgressBar.style.width = "100%";
            aiStatusText.textContent = "AI Verification Complete!";

            // SHOW FINISH BUTTON
            if (closeAiModalBtn) {
                closeAiModalBtn.style.display = 'inline-block';
                closeAiModalBtn.textContent = "Finish & View Results";
                closeAiModalBtn.classList.remove('secondary-btn');
                closeAiModalBtn.classList.add('primary-btn');

                closeAiModalBtn.onclick = () => {
                    if (aiModal) aiModal.classList.add('hidden');

                    try {
                        const aiResultCard = document.getElementById('ai-result-card');
                        if (aiResultCard) aiResultCard.classList.remove('hidden');

                        const aiMatchCount = aiProcessedData.filter(r => r.MERGE === 'Yes').length;
                        const aiNoMatchCount = aiProcessedData.length - aiMatchCount;

                        const aiWinnerSource = aiProcessedData.filter(r => r.WINNING_S4_ID && r.WINNING_S4_ID === r.SOURCE_S4_ID).length;
                        const aiWinnerMatched = aiProcessedData.filter(r => r.WINNING_S4_ID && r.WINNING_S4_ID === r.MATCHED_S4_ID).length;
                        const aiNoWinner = aiProcessedData.length - (aiWinnerSource + aiWinnerMatched);

                        const summaryEl = document.getElementById('ai-result-summary');
                        if (summaryEl) summaryEl.textContent = `AI Verified ${aiProcessedData.length} records. Found ${aiMatchCount} Matches.`;

                        setTimeout(() => {
                            if (typeof renderAICharts === 'function') {
                                renderAICharts(aiMatchCount, aiNoMatchCount, aiWinnerSource, aiWinnerMatched, aiNoWinner);
                            }
                        }, 100);

                        const aiWorksheet = XLSX.utils.json_to_sheet(aiProcessedData);
                        const aiWorkbook = XLSX.utils.book_new();
                        XLSX.utils.book_append_sheet(aiWorkbook, aiWorksheet, "AI Verified Data");

                        const downloadAiBtn = document.getElementById('download-ai-btn');
                        if (downloadAiBtn) {
                            const newBtn = downloadAiBtn.cloneNode(true);
                            if (downloadAiBtn.parentNode) downloadAiBtn.parentNode.replaceChild(newBtn, downloadAiBtn);
                            newBtn.onclick = () => {
                                XLSX.writeFile(aiWorkbook, `ai_verified_${modelType}_output.xlsx`);
                            };
                        }
                    } catch (e) {
                        console.error("Error in finish handler:", e);
                        alert("Error showing results.");
                    }
                };
            }

            if (aiProcessBtn) {
                aiProcessBtn.setAttribute('data-state', 'done');
                aiProcessBtn.textContent = "AI Verification Complete";
                aiProcessBtn.classList.add('success-btn');
            }
            if (downloadBtn) downloadBtn.textContent = "Download Standard Result";

        } catch (err) {
            console.error("AI Processing Error:", err);
            aiStatusText.innerHTML = `<span style="color: #ef4444;">Error: ${err.message}</span>`;

            if (closeAiModalBtn) {
                closeAiModalBtn.style.display = 'inline-block';
                closeAiModalBtn.textContent = "Close";
                closeAiModalBtn.onclick = () => aiModal.classList.add('hidden');
            }

            if (aiProcessBtn) {
                aiProcessBtn.setAttribute('data-state', 'idle');
                aiProcessBtn.disabled = false;
                aiProcessBtn.style.opacity = '1';
            }
        }
    }

    let matchChartInstance = null;
    let winnerChartInstance = null;

    function renderCharts(match, noMatch, winSrc, winMat, noWin) {
        // Destroy existing charts if re-running
        if (matchChartInstance) matchChartInstance.destroy();
        if (winnerChartInstance) winnerChartInstance.destroy();

        // Match Chart
        const ctxMatch = document.getElementById('matchChart').getContext('2d');
        matchChartInstance = new Chart(ctxMatch, {
            type: 'doughnut',
            data: {
                labels: ['Matched', 'Unmatched'],
                datasets: [{
                    data: [match, noMatch],
                    backgroundColor: ['#10b981', '#ef4444'],
                    borderWidth: 0
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                plugins: {
                    legend: { position: 'bottom', labels: { color: '#94a3b8' } }
                }
            }
        });

        // Winner Chart
        const ctxWinner = document.getElementById('winnerChart').getContext('2d');
        winnerChartInstance = new Chart(ctxWinner, {
            type: 'bar',
            data: {
                labels: ['Source Wins', 'Matched Wins', 'None'],
                datasets: [{
                    label: 'Records',
                    data: [winSrc, winMat, noWin],
                    backgroundColor: ['#6366f1', '#8b5cf6', '#64748b'],
                    borderWidth: 0
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                scales: {
                    y: { beginAtZero: true, ticks: { color: '#94a3b8' }, grid: { color: '#334155' } },
                    x: { ticks: { color: '#94a3b8' }, grid: { display: false } }
                },
                plugins: {
                    legend: { display: false }
                }
            }
        });
    }

    let aiMatchChartInstance = null;
    let aiWinnerChartInstance = null;

    function renderAICharts(match, noMatch, winSrc, winMat, noWin) {
        if (aiMatchChartInstance) aiMatchChartInstance.destroy();
        if (aiWinnerChartInstance) aiWinnerChartInstance.destroy();

        // AI Match Chart
        const ctxMatch = document.getElementById('aiMatchChart').getContext('2d');
        aiMatchChartInstance = new Chart(ctxMatch, {
            type: 'doughnut',
            data: {
                labels: ['AI Matched', 'AI Unmatched'],
                datasets: [{
                    data: [match, noMatch],
                    backgroundColor: ['#8b5cf6', '#f472b6'], // Violet/Pink for AI
                    borderWidth: 0
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                plugins: {
                    legend: { position: 'bottom', labels: { color: '#94a3b8' } }
                }
            }
        });

        // AI Winner Chart
        const ctxWinner = document.getElementById('aiWinnerChart').getContext('2d');
        aiWinnerChartInstance = new Chart(ctxWinner, {
            type: 'bar',
            data: {
                labels: ['Source Wins', 'Matched Wins', 'None'],
                datasets: [{
                    label: 'AI Records',
                    data: [winSrc, winMat, noWin],
                    backgroundColor: ['#8b5cf6', '#d946ef', '#64748b'],
                    borderWidth: 0
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                scales: {
                    y: { beginAtZero: true, ticks: { color: '#94a3b8' }, grid: { color: '#334155' } },
                    x: { ticks: { color: '#94a3b8' }, grid: { display: false } }
                },
                plugins: {
                    legend: { display: false }
                }
            }
        });
    }

    function normalize(text, isAddress = false) {
        if (!text) return '';
        let str = text.toString().toLowerCase().trim();

        // Handle "No active LOTS" specifically
        if (str === "no active lots") return "no";

        str = str.normalize("NFD")
            .replace(/[\u0300-\u036f]/g, "")
            .replace(/ł/g, "l")
            .replace(/ß/g, "ss")
            //.replace(/-/g, " ") // Keep hyphens for some context or replace? workflow said replace.
            .replace(/-/g, " ")
            .replace(/[^a-z0-9 ]/g, " ")
            .replace(/\s+/g, " ");

        if (isAddress) {
            str = expandAddress(str);
        }

        return str.trim();
    }

    function expandAddress(text) {
        const abbrevs = {
            "st": "street",
            "ave": "avenue",
            "rd": "road",
            "blvd": "boulevard",
            "dr": "drive",
            "ln": "lane",
            "ct": "court",
            "pl": "place",
            "sq": "square",
            "n": "north",
            "s": "south",
            "e": "east",
            "w": "west",
            "apt": "apartment",
            "ste": "suite",
            "p o box": "po box"
        };

        return text.split(' ').map(word => abbrevs[word] || word).join(' ');
    }

    function calculateSimilarity(a, b) {
        if (a === b) return 1.0;
        if (!a || !b) return 0.0;

        const len = Math.max(a.length, b.length);
        const dist = levenshtein(a, b);
        return 1.0 - (dist / len);
    }

    function levenshtein(a, b) {
        if (a.length < b.length) [a, b] = [b, a];
        if (b.length === 0) return a.length;
        let prevRow = Array.from({ length: b.length + 1 }, (_, i) => i);
        for (let i = 1; i <= a.length; i++) {
            let currRow = [i];
            for (let j = 1; j <= b.length; j++) {
                let cost = a[i - 1] === b[j - 1] ? 0 : 1;
                currRow[j] = Math.min(currRow[j - 1] + 1, prevRow[j] + 1, prevRow[j - 1] + cost);
            }
            prevRow = currRow;
        }
        return prevRow[b.length];
    }

    function processRow(originalRow, config) {
        // Helper to get value regardless of key variations (case, underscores, spaces)
        function getVal(prefix, name) {
            const searchKey = (prefix + "_" + name).toUpperCase().replace(/[\s_?]/g, "");

            const foundKey = Object.keys(originalRow).find(k => {
                const normalizedK = k.toUpperCase().replace(/[\s_?]/g, "");
                return normalizedK === searchKey;
            });

            return foundKey ? originalRow[foundKey] : "";
        }

        // Create a new object to act as the filtered output row
        const row = {};

        // Mapping base field names
        const fieldNames = [
            "FULLNAME", "FULLADDRESSLINE", "CLEANERADDRESS",
            "CITY", "POSTALCODE", "S4_ID",
            "Open Orders on S4?", "Other Activity on S4?",
            "S4 BPF", "Sales on LOTS?"
        ];

        fieldNames.forEach(name => {
            const cleanName = name.replace(/\?|on S4|on LOTS/g, "").replace(/\s+/g, "_").replace(/_$/, "");

            // Try matching original name plus variations if not found
            let sourceVal = getVal("SOURCE", name);
            if (!sourceVal && name === "CLEANERADDRESS") {
                sourceVal = getVal("SOURCE", "CLEANADDRESS") || getVal("SOURCE", "CLEANSERADDRESS") || getVal("SOURCE", "CLEAN_ADDRESS");
            }
            if (!sourceVal && name === "FULLADDRESSLINE") {
                sourceVal = getVal("SOURCE", "FULLADDRESS");
            }

            let matchedVal = getVal("MATCHED", name);
            if (!matchedVal && name === "CLEANERADDRESS") {
                matchedVal = getVal("MATCHED", "CLEANADDRESS") || getVal("MATCHED", "CLEANSERADDRESS") || getVal("MATCHED", "CLEAN_ADDRESS");
            }
            if (!matchedVal && name === "FULLADDRESSLINE") {
                matchedVal = getVal("MATCHED", "FULLADDRESS");
            }

            row["SOURCE_" + cleanName] = sourceVal;
            row["MATCHED_" + cleanName] = matchedVal;
        });

        const nameSim = config.name.enabled ? calculateSimilarity(normalize(row["SOURCE_FULLNAME"]), normalize(row["MATCHED_FULLNAME"])) : 0;
        const fullAddrSim = config.fullAddr.enabled ? calculateSimilarity(normalize(row["SOURCE_FULLADDRESSLINE"], true), normalize(row["MATCHED_FULLADDRESSLINE"], true)) : 0;
        const cleanAddrSim = config.cleanAddr.enabled ? calculateSimilarity(normalize(row["SOURCE_CLEANERADDRESS"], true), normalize(row["MATCHED_CLEANERADDRESS"], true)) : 0;
        const citySim = config.city.enabled ? calculateSimilarity(normalize(row["SOURCE_CITY"]), normalize(row["MATCHED_CITY"])) : 0;
        const postalSim = config.postal.enabled ? calculateSimilarity(normalize(row["SOURCE_POSTALCODE"]), normalize(row["MATCHED_POSTALCODE"])) : 0;

        // Convert similarity scores (0-1) to percentages (0-100)
        const namePercent = Math.round(nameSim * 100);
        const fullAddrPercent = Math.round(fullAddrSim * 100);
        const cleanAddrPercent = Math.round(cleanAddrSim * 100);
        const cityPercent = Math.round(citySim * 100);
        const postalPercent = Math.round(postalSim * 100);

        // Check if each enabled field meets its individual threshold
        const namePass = !config.name.enabled || (namePercent >= config.name.threshold);
        const fullAddrPass = !config.fullAddr.enabled || (fullAddrPercent >= config.fullAddr.threshold);
        const cleanAddrPass = !config.cleanAddr.enabled || (cleanAddrPercent >= config.cleanAddr.threshold);
        const cityPass = !config.city.enabled || (cityPercent >= config.city.threshold);
        const postalPass = !config.postal.enabled || (postalPercent >= config.postal.threshold);

        // ALL enabled fields must pass their thresholds for a match
        const allFieldsPass = namePass && fullAddrPass && cleanAddrPass && cityPass && postalPass;

        // Calculate average similarity for display purposes
        const enabledScores = [];
        if (config.name.enabled) enabledScores.push(namePercent);
        if (config.fullAddr.enabled) enabledScores.push(fullAddrPercent);
        if (config.cleanAddr.enabled) enabledScores.push(cleanAddrPercent);
        if (config.city.enabled) enabledScores.push(cityPercent);
        if (config.postal.enabled) enabledScores.push(postalPercent);

        const avgPercent = enabledScores.length > 0
            ? Math.round(enabledScores.reduce((a, b) => a + b, 0) / enabledScores.length)
            : 0;

        row["MATCH_PERCENT"] = avgPercent + "%";
        row["MERGE"] = allFieldsPass ? "Yes" : "No";

        // Individual field match results with percentages
        row["NAME_MATCH"] = config.name.enabled ? `${namePass ? "Yes" : "No"} (${namePercent}%)` : "Disabled";
        row["FULLADDRESS_MATCH"] = config.fullAddr.enabled ? `${fullAddrPass ? "Yes" : "No"} (${fullAddrPercent}%)` : "Disabled";
        row["CLEANSERADDRESS_MATCH"] = config.cleanAddr.enabled ? `${cleanAddrPass ? "Yes" : "No"} (${cleanAddrPercent}%)` : "Disabled";
        row["CITY_MATCH"] = config.city.enabled ? `${cityPass ? "Yes" : "No"} (${cityPercent}%)` : "Disabled";
        row["POSTAL_MATCH"] = config.postal.enabled ? `${postalPass ? "Yes" : "No"} (${postalPercent}%)` : "Disabled";

        // --- Winner Logic ---
        row["WINNING_S4_ID"] = "";
        row["WIN_REASON"] = "";

        if (row["MERGE"] === "Yes") {
            const sourceId = row["SOURCE_S4_ID"] || "";
            const matchedId = row["MATCHED_S4_ID"] || "";

            const srcOpen = normalize(row["SOURCE_Open_Orders_on_S4"]);
            const matOpen = normalize(row["MATCHED_Open_Orders_on_S4"]);
            const srcOther = normalize(row["SOURCE_Other_Activity_on_S4"]);
            const matOther = normalize(row["MATCHED_Other_Activity_on_S4"]);
            const srcBpf = normalize(row["SOURCE_S4_BPF"]);
            const matBpf = normalize(row["MATCHED_S4_BPF"]);
            const srcSales = normalize(row["SOURCE_Sales_on_LOTS"]);
            const matSales = normalize(row["MATCHED_Sales_on_LOTS"]);

            let winningS4 = "";
            let winReason = "";

            if (srcOpen === "yes" && matOpen !== "yes") {
                winningS4 = sourceId;
                winReason = "Open Orders";
            } else if (matOpen === "yes" && srcOpen !== "yes") {
                winningS4 = matchedId;
                winReason = "Open Orders";
            }

            if (!winningS4) {
                if (srcOther === "yes" && matOther !== "yes") {
                    winningS4 = sourceId;
                    winReason = "Other Activity";
                } else if (matOther === "yes" && srcOther !== "yes") {
                    winningS4 = matchedId;
                    winReason = "Other Activity";
                }
            }

            if (!winningS4) {
                // Normalization converts "Sold-to" -> "sold to"
                const targetBpf = "sold to";
                if (srcBpf === targetBpf && matBpf !== targetBpf) {
                    winningS4 = sourceId;
                    winReason = "Sold-to Source BPF";
                } else if (matBpf === targetBpf && srcBpf !== targetBpf) {
                    winningS4 = matchedId;
                    winReason = "Sold-to Matched BPF";
                }
            }

            if (!winningS4) {
                if (srcSales === "yes" && matSales !== "yes") {
                    winningS4 = sourceId;
                    winReason = "Sales";
                } else if (matSales === "yes" && srcSales !== "yes") {
                    winningS4 = matchedId;
                    winReason = "Sales";
                }
            }

            row["WINNING_S4_ID"] = winningS4;
            row["WIN_REASON"] = winReason;
        }

        return row;
    }

    function showError(message) {
        statusCard.classList.add('hidden');
        uploadCard.classList.add('hidden');
        errorCard.classList.remove('hidden');
        document.getElementById('error-message').textContent = message;
    }
});
