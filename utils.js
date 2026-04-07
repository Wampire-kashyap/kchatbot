// ============================================================
// Shared Utilities — DRY helpers for both script.js & admin.js
// ============================================================

const ChatbotUtils = (function () {

    // ============================================================
    // HTML Sanitizer — prevents stored XSS (Fixes S-3, S-5)
    // ============================================================
    function sanitizeHtml(str) {
        if (typeof str !== 'string') return str === null || str === undefined ? '' : String(str);
        return str
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;')
            .replace(/'/g, '&#39;');
    }


    // ============================================================
    // Safe HTML/JS Escaping for inline onclick attributes (Fixes B2)
    // ============================================================
    function escapeForInlineHandler(text) {
        if (typeof text !== 'string') return '';
        return text
            .replace(/\\/g, '\\\\')
            .replace(/'/g, "\\'")
            .replace(/"/g, '&quot;')
            .replace(/`/g, '\\`')
            .replace(/\n/g, '\\n')
            .replace(/\r/g, '\\r');
    }

    // ============================================================
    // Quote-aware CSV line parser (Fixes R3 — replaces 3 copies)
    // ============================================================
    function parseCSVLine(line) {
        const cols = [];
        let inQuotes = false;
        let current = '';

        for (let i = 0; i < line.length; i++) {
            const char = line[i];
            const nextChar = line[i + 1];

            if (char === '"' && inQuotes && nextChar === '"') {
                // Escaped quote inside quoted field
                current += '"';
                i++; // skip next quote
            } else if (char === '"') {
                inQuotes = !inQuotes;
            } else if (char === ',' && !inQuotes) {
                cols.push(current.trim());
                current = '';
            } else {
                current += char;
            }
        }
        cols.push(current.trim());
        return cols;
    }

    // ============================================================
    // Unified CSV Export (Fixes R4 — replaces 3 implementations)
    // ============================================================
    function exportToCsv(filename, data, customHeaders) {
        if (!data || data.length === 0) {
            alert('No data available to export.');
            return;
        }

        let csvStr = '';

        if (customHeaders) {
            csvStr += customHeaders.join(',') + '\r\n';
        } else if (data.length > 0) {
            csvStr += Object.keys(data[0]).join(',') + '\r\n';
        }

        for (let i = 0; i < data.length; i++) {
            let line = '';
            const keys = customHeaders || Object.keys(data[i]);
            for (const key of (customHeaders ? Object.keys(data[i]) : keys)) {
                if (line !== '') line += ',';
                let val = data[i][key];
                if (Array.isArray(val)) {
                    val = val.join(';');
                }
                if (typeof val === 'string') {
                    val = '"' + val.replace(/"/g, '""') + '"';
                } else if (val === null || val === undefined) {
                    val = '';
                }
                line += val;
            }
            csvStr += line + '\r\n';
        }

        const blob = new Blob([csvStr], { type: 'text/csv;charset=utf-8;' });
        const link = document.createElement('a');
        const url = URL.createObjectURL(blob);
        link.setAttribute('href', url);
        link.setAttribute('download', filename);
        link.style.visibility = 'hidden';
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        URL.revokeObjectURL(url);
    }

    // ============================================================
    // DRY JSON Data Fetcher (Fixes R1)
    // ============================================================
    async function loadJSON(url, fallback) {
        try {
            const response = await fetch(url);
            if (!response.ok) throw new Error(`HTTP ${response.status}`);
            return await response.json();
        } catch (e) {
            console.error(`Failed to load ${url}:`, e);
            return fallback !== undefined ? fallback : [];
        }
    }

    // ============================================================
    // Detect CSV header row
    // ============================================================
    function getCSVStartIndex(validLines, headerKeywords) {
        if (validLines.length > 0) {
            const firstLineLower = validLines[0].toLowerCase();
            for (const kw of headerKeywords) {
                if (firstLineLower.includes(kw.toLowerCase())) return 1;
            }
        }
        return 0;
    }

    // ============================================================
    // Build feedback HTML helper (Fixes R5)
    // ============================================================
    function buildFeedbackHtml(questionText, answerText, department, logEntryId) {
        const safeQ = escapeForInlineHandler(questionText);
        const safeA = escapeForInlineHandler(answerText);
        const safeDept = escapeForInlineHandler(department);
        return `
            <div class="feedback-container">
                <div class="feedback-text">Was this helpful?</div>
                <div class="feedback-btns">
                    <button class="feedback-btn" data-log-id="${logEntryId || ''}" onclick="handleFeedback(true, '${safeQ}', '${safeA}', '${safeDept}', this)">👍 Yes</button>
                    <button class="feedback-btn" data-log-id="${logEntryId || ''}" onclick="handleFeedback(false, '${safeQ}', '${safeA}', '${safeDept}', this)">👎 No</button>
                </div>
            </div>
        `;
    }

    return {
        sanitizeHtml,
        escapeForInlineHandler,
        parseCSVLine,
        exportToCsv,
        loadJSON,
        getCSVStartIndex,
        buildFeedbackHtml
    };
})();
