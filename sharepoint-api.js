// ============================================================
// SharePoint API Module — Simplified for Static File Deployment
// ============================================================
// MODE: Uses JSON files (faq.json, users.json, resources.json)
// No SharePoint Lists required. Just upload files and go.
// ============================================================

const SharePointAPI = (function() {
    let usersCache = null;
    let usersCachePromise = null;

    // ============================================================
    // TMID Validation — from users.json
    // ============================================================
    async function loadUsers() {
        if (usersCache) return usersCache;
        if (!usersCachePromise) {
            usersCachePromise = fetch('users.json')
                .then(response => {
                    if (!response.ok) throw new Error(`HTTP ${response.status}`);
                    return response.json();
                })
                .then(users => {
                    usersCache = Array.isArray(users) ? users : [];
                    return usersCache;
                })
                .catch(error => {
                    usersCachePromise = null;
                    throw error;
                });
        }

        return usersCachePromise;
    }

    async function validateTMID(tmid) {
        try {
            if (!tmid) return null;
            const users = await loadUsers();
            const user = users.find(u => u.id.toLowerCase() === tmid.toLowerCase());
            if (user) {
                return {
                    tmid: user.id,
                    name: user.name,
                    email: user.email || `${user.id.toLowerCase()}@company.com`,
                    isAdmin: user.isAdmin === true
                };
            }
            return null;
        } catch (e) {
            console.error('[Chatbot] Failed to validate TMID:', e);
            return null;
        }
    }

    // ============================================================
    // Query Logging — stored in sessionStorage for admin dashboard
    // FIX B6: Now returns a Promise for consistency with .then() calls
    // ============================================================
    function logQuery(tmid, userName, userEmail, question, answer, status, feedback, chatContext) {
        return new Promise((resolve) => {
            const logEntry = {
                Id: Date.now(),
                timestamp: new Date().toISOString(),
                Created: new Date().toISOString(),
                Title: question,
                TMID: tmid,
                UserName: userName,
                UserEmail: userEmail,
                AnswerProvided: answer,
                Status: status,
                Feedback: feedback || '',
                ChatContext: chatContext || ''
            };

            // Store in sessionStorage so admin dashboard can display logs
            const logs = JSON.parse(sessionStorage.getItem('chatbot_logs') || '[]');
            logs.push(logEntry);
            sessionStorage.setItem('chatbot_logs', JSON.stringify(logs));

            console.log('[Chatbot] Interaction logged:', logEntry.Title, '→', logEntry.Status);
            resolve({ success: true, itemId: logEntry.Id });
        });
    }

    // ============================================================
    // Update Feedback on existing log
    // ============================================================
    function updateFeedback(itemId, feedback) {
        if (!itemId) return;
        const logs = JSON.parse(sessionStorage.getItem('chatbot_logs') || '[]');
        const entry = logs.find(l => l.Id === itemId);
        if (entry) {
            entry.Feedback = feedback;
            sessionStorage.setItem('chatbot_logs', JSON.stringify(logs));
            console.log('[Chatbot] Feedback updated:', feedback);
        }
    }

    // ============================================================
    // Update routing/status on existing log
    // ============================================================
    function updateLogEntry(itemId, updates) {
        if (!itemId || !updates) return;
        const logs = JSON.parse(sessionStorage.getItem('chatbot_logs') || '[]');
        const entry = logs.find(l => l.Id === itemId);
        if (entry) {
            Object.assign(entry, updates);
            sessionStorage.setItem('chatbot_logs', JSON.stringify(logs));
            console.log('[Chatbot] Log updated:', itemId);
        }
    }

    // ============================================================
    // Fetch logs (for admin dashboard)
    // ============================================================
    function fetchLogs() {
        return JSON.parse(sessionStorage.getItem('chatbot_logs') || '[]');
    }

    // ============================================================
    // Mode indicator
    // ============================================================
    function getMode() {
        if (window.location.hostname.includes('sharepoint.com')) return 'sharepoint';
        return 'localhost';
    }

    return {
        validateTMID,
        logQuery,
        updateFeedback,
        updateLogEntry,
        fetchLogs,
        getMode
    };

})();
