// ============================================================
// Internal Support Chatbot — Main Script
// Uses SharePointAPI module for authentication & logging
// Uses ChatbotUtils for shared helpers
// ============================================================

let faqs = [];
let resources = [];
let departments = [];
let currentUser = null;       // { tmid, name, email }
let chatHistory = [];          // in-memory only

// ============================================================
// Initialization
// ============================================================
document.addEventListener('DOMContentLoaded', async () => {
    await initData();
    setupEventListeners();
    await checkSession();
    showEnvironmentBadge();
});

async function initData() {
    // Use shared loader (Fixes R1)
    faqs = await ChatbotUtils.loadJSON('faq.json', []);
    resources = await ChatbotUtils.loadJSON('resources.json', []);
    departments = await ChatbotUtils.loadJSON('departments.json', []);
    prepareSearchData();
}

function prepareSearchData() {
    faqs = faqs.map(faq => ({
        ...faq,
        _questionLower: (faq.question || '').toLowerCase(),
        _keywordsLower: Array.isArray(faq.keywords) ? faq.keywords.map(kw => String(kw).toLowerCase()) : []
    }));

    resources = resources.map(resource => ({
        ...resource,
        _titleLower: (resource.title || '').toLowerCase(),
        _keywordsLower: Array.isArray(resource.keywords) ? resource.keywords.map(kw => String(kw).toLowerCase()) : []
    }));
}

// Show a small badge in header indicating which mode is active
function showEnvironmentBadge() {
    const mode = SharePointAPI.getMode();
    const statusEl = document.querySelector('.status');
    if (statusEl && mode === 'localhost') {
        statusEl.innerHTML = `<span class="status-dot" style="background: #f59e0b;"></span> Localhost Mode`;
    }
}

// ============================================================
// Session Management
// ============================================================
async function checkSession() {
    const savedUser = sessionStorage.getItem('current_user');
    if (savedUser) {
        try {
            const sessionUser = JSON.parse(savedUser);
            const verifiedUser = await SharePointAPI.validateTMID(sessionUser.tmid || sessionUser.id);

            if (verifiedUser) {
                currentUser = verifiedUser;
                sessionStorage.setItem('current_user', JSON.stringify(verifiedUser));
                document.getElementById('login-modal').style.display = 'none';
                document.getElementById('chat-container').style.display = 'flex';
                loadChatHistory();
                return;
            }
        } catch (error) {
            console.error('Failed to restore session:', error);
        }

        sessionStorage.removeItem('current_user');
    }
}

// ============================================================
// Event Listeners
// ============================================================
function setupEventListeners() {
    const loginBtn = document.getElementById('login-btn');
    const tmInput = document.getElementById('tm-id-input');
    const sendBtn = document.getElementById('send-btn');
    const msgInput = document.getElementById('message-input');

    loginBtn.addEventListener('click', handleLogin);
    tmInput.addEventListener('keypress', (e) => { if (e.key === 'Enter') handleLogin(); });

    sendBtn.addEventListener('click', () => handleSend());
    msgInput.addEventListener('keypress', (e) => {
        if (e.key === 'Enter') handleSend();
    });

    msgInput.addEventListener('input', (e) => {
        showSuggestions(e.target.value);
    });

    document.addEventListener('click', (e) => {
        if (!e.target.closest('.chat-input-area') && !e.target.closest('.suggestions-container')) {
            document.getElementById('suggestions-container').style.display = 'none';
        }
    });
}

// ============================================================
// Login — TMID Validation via SharePoint API
// ============================================================
async function handleLogin() {
    const tmId = document.getElementById('tm-id-input').value.trim();
    const errorText = document.getElementById('login-error');
    const loginBtn = document.getElementById('login-btn');

    if (!tmId) {
        errorText.textContent = 'Please enter your TM ID.';
        errorText.style.display = 'block';
        return;
    }

    // Show loading state
    loginBtn.disabled = true;
    loginBtn.textContent = 'Validating...';
    errorText.style.display = 'none';

    try {
        // Validate TMID against EMPLOYEE_MASTER (or fallback to users.json)
        const user = await SharePointAPI.validateTMID(tmId);

        if (user) {
            currentUser = user;
            sessionStorage.setItem('current_user', JSON.stringify(user));
            document.getElementById('login-modal').style.display = 'none';
            document.getElementById('chat-container').style.display = 'flex';
            errorText.style.display = 'none';

            // FIX S-2: Only show admin link to users with isAdmin flag
            const adminLink = document.getElementById('admin-link');
            if (adminLink) {
                adminLink.style.display = user.isAdmin ? 'flex' : 'none';
            }

            setTimeout(() => {
                const safeName = ChatbotUtils.sanitizeHtml(user.name);
                addMessage(`Hi ${safeName}! 👋 How can I help you today?`, 'bot');
                // Show recommended/featured questions after greeting
                showRecommendedQuestions();
            }, 500);
        } else {
            errorText.textContent = 'Invalid TMID. Access denied.';
            errorText.style.display = 'block';
        }
    } catch (error) {
        console.error('Login validation error:', error);
        errorText.textContent = 'Validation failed. Please try again.';
        errorText.style.display = 'block';
    } finally {
        // Reset button
        loginBtn.disabled = false;
        loginBtn.textContent = 'Start Chat';
    }
}

// ============================================================
// Featured / Recommended Questions
// ============================================================
function showRecommendedQuestions() {
    const container = document.getElementById('recommended-questions');
    if (!container) return;

    // Show exactly the FAQs selected by admin, capped at 5
    const featured = faqs.filter(f => f.featured === true).slice(0, 5);

    if (featured.length === 0) {
        container.style.display = 'none';
        return;
    }

    const pillsHtml = featured.map(faq => {
        const safeQ = ChatbotUtils.escapeForInlineHandler(faq.question);
        const displayQ = ChatbotUtils.sanitizeHtml(faq.question);
        return `<button class="recommended-pill" onclick="handleSend('${safeQ}')">
            <i class="fa-solid fa-lightbulb"></i> ${displayQ}
        </button>`;
    }).join('');

    container.innerHTML = `
        <div class="recommended-label">
            <i class="fa-solid fa-star"></i> Frequently Asked
        </div>
        <div class="recommended-pills">
            ${pillsHtml}
        </div>
    `;
    container.style.display = 'block';

    // Scroll to bottom
    const chatMessages = document.getElementById('chat-messages');
    if (chatMessages) chatMessages.scrollTop = chatMessages.scrollHeight;
}

// ============================================================
// Send Message
// ============================================================
window.handleSend = function(textOverride = null) {
    const msgInput = document.getElementById('message-input');
    const text = textOverride || msgInput.value.trim();
    if (!text) return;

    document.getElementById('suggestions-container').style.display = 'none';
    msgInput.value = '';

    // Hide recommended questions after first interaction
    const recContainer = document.getElementById('recommended-questions');
    if (recContainer) recContainer.style.display = 'none';

    addMessage(text, 'user');
    showTyping();

    setTimeout(() => {
        removeTyping();
        processQuestion(text);
    }, 800 + Math.random() * 500);
}

// ============================================================
// Message Display (Fixes R2 — merged addMessageHistory into addMessage)
// ============================================================
function addMessage(text, sender, htmlContent = null, save = true, customTime = null) {
    const container = document.getElementById('chat-messages');

    const wrapper = document.createElement('div');
    wrapper.className = `message-wrapper ${sender}`;

    const msgDiv = document.createElement('div');
    msgDiv.className = `message ${sender}`;

    if (htmlContent) {
        msgDiv.innerHTML = htmlContent;
    } else {
        msgDiv.textContent = text;
    }

    const time = customTime || new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
    const timeSpan = document.createElement('span');
    timeSpan.className = 'timestamp';
    timeSpan.textContent = time;

    wrapper.appendChild(msgDiv);
    wrapper.appendChild(timeSpan);

    container.appendChild(wrapper);
    container.scrollTop = container.scrollHeight;

    if (save) {
        chatHistory.push({ text: htmlContent || text, sender, time, isHtml: !!htmlContent });
    }
}

function loadChatHistory() {
    if (chatHistory.length === 0) {
        setTimeout(() => {
            const safeName = ChatbotUtils.sanitizeHtml(currentUser.name);
            addMessage(`Welcome back, ${safeName}! How can I help you today?`, 'bot');
            showRecommendedQuestions();

            // FIX S-2: Show/hide admin link on session restore
            const adminLink = document.getElementById('admin-link');
            if (adminLink) {
                adminLink.style.display = currentUser.isAdmin ? 'flex' : 'none';
            }
        }, 500);
        return;
    }
    // Replay history using the unified addMessage with customTime (Fixes R2)
    chatHistory.forEach(m => {
        if (m.isHtml) {
            addMessage('', m.sender, m.text, false, m.time);
        } else {
            addMessage(m.text, m.sender, null, false, m.time);
        }
    });
}

// ============================================================
// Typing Indicator
// ============================================================
function showTyping() {
    const container = document.getElementById('chat-messages');
    const wrapper = document.createElement('div');
    wrapper.className = `message-wrapper bot typing-msg`;
    wrapper.id = 'typing-indicator';

    const msgDiv = document.createElement('div');
    msgDiv.className = `message bot typing-indicator`;
    msgDiv.innerHTML = `<span></span><span></span><span></span>`;

    wrapper.appendChild(msgDiv);
    container.appendChild(wrapper);
    container.scrollTop = container.scrollHeight;
}

function removeTyping() {
    const el = document.getElementById('typing-indicator');
    if (el) el.remove();
}

// ============================================================
// Question Processing & Matching (Fixes B1, B2, B7, R5)
// ============================================================
function processQuestion(text) {
    const lowerText = text.toLowerCase();

    const faqResult = findBestMatch(faqs, lowerText, 'faq');
    const resourceResult = findBestMatch(resources, lowerText, 'resource');

    let bestMatch = faqResult.item;
    let maxMatches = faqResult.score;
    let matchType = faqResult.type;

    // Only prefer resource over FAQ if it has strictly more matches
    if (resourceResult.score > maxMatches) {
        bestMatch = resourceResult.item;
        maxMatches = resourceResult.score;
        matchType = resourceResult.type;
    }

    if (bestMatch && maxMatches > 0) {
        let responseHtml = '';
        let answerForLog = '';

        if (matchType === 'faq') {
            answerForLog = bestMatch.answer;
            // FIX S-5: Sanitize FAQ answer before innerHTML to prevent stored XSS from admin-uploaded content
            const safeAnswer = ChatbotUtils.sanitizeHtml(bestMatch.answer);
            responseHtml = `
                <div>${safeAnswer}</div>
                ${ChatbotUtils.buildFeedbackHtml(text, bestMatch.answer, bestMatch.department, '')}
            `;
        } else {
            const iconClass = bestMatch.type === 'Document' ? 'fa-file-pdf' : 'fa-link';
            const actionText = bestMatch.type === 'Document' ? 'View Document' : 'Open Portal';
            answerForLog = `Resource: ${bestMatch.title} (${actionText})`;
            // FIX S-5: Sanitize resource title
            const safeTitle = ChatbotUtils.sanitizeHtml(bestMatch.title);
            responseHtml = `
                <div class="resource-card">
                    <div class="resource-icon"><i class="fa-solid ${iconClass}"></i></div>
                    <div class="resource-info">
                        <h4>${safeTitle}</h4>
                        <a href="${ChatbotUtils.sanitizeHtml(bestMatch.url)}" target="_blank" class="resource-link">${actionText}</a>
                    </div>
                </div>
                ${ChatbotUtils.buildFeedbackHtml(text, answerForLog, bestMatch.department, '')}
            `;
        }

        addMessage('', 'bot', responseHtml);
        const latestBotMessage = document.querySelector('#chat-messages .message-wrapper:last-child');

        // Log to SharePoint USER_QUERIES_LOG
        // FIX B7: Use data-log-id attribute instead of global lastLogItemId
        SharePointAPI.logQuery(
            currentUser.tmid, currentUser.name, currentUser.email,
            text, answerForLog, 'Answered', ''
        ).then(result => {
            // Update the feedback buttons with the correct log entry ID
            const feedbackBtns = latestBotMessage ? latestBotMessage.querySelectorAll('.feedback-btn[data-log-id=""]') : [];
            feedbackBtns.forEach(btn => {
                btn.setAttribute('data-log-id', result.itemId);
            });
        });

    } else {
        const responseHtml = `
            <div>I couldn't find an exact answer to your question. Please select a department to connect with human support:</div>
            ${getEscalationHtml(text)}
        `;
        addMessage('', 'bot', responseHtml);

        // Build chat context for escalation
        const chatContext = buildChatContext(text);

        // Log escalation to SharePoint
        SharePointAPI.logQuery(
            currentUser.tmid, currentUser.name, currentUser.email,
            text, 'No match found — Escalated', 'Escalated', '', chatContext
        ).then(result => {
            // Store context in sessionStorage for audit trail
            sessionStorage.setItem('escalation_context', JSON.stringify({
                logId: result.itemId,
                question: text,
                user: currentUser,
                chatContext: chatContext,
                timestamp: new Date().toISOString()
            }));
        });
    }
}

// ============================================================
// Build Chat Context for Escalation (New Feature)
// ============================================================
function buildChatContext() {
    // Get last 5 exchanges (10 messages) from chat history
    const recentHistory = chatHistory.slice(-10);
    let contextLines = recentHistory.map(m => {
        const role = m.sender === 'user' ? 'User' : 'Bot';
        const msgText = m.isHtml ? '[Rich content]' : m.text;
        return `- ${role}: ${msgText}`;
    });
    return contextLines.join('\n');
}

function findBestMatch(items, lowerText, type) {
    let bestItem = null;
    let bestScore = 0;

    items.forEach(item => {
        const matches = scoreKnowledgeMatch(item, lowerText, type);
        if (matches > bestScore) {
            bestScore = matches;
            bestItem = item;
        }
    });

    return { item: bestItem, score: bestScore, type };
}

function scoreKnowledgeMatch(item, lowerText, type) {
    const keywords = item._keywordsLower || [];
    let matches = 0;

    keywords.forEach(keyword => {
        if (keyword && lowerText.includes(keyword)) {
            matches++;
        }
    });

    const titleField = type === 'faq' ? item._questionLower : item._titleLower;
    if (titleField && lowerText.length > 5 && titleField.includes(lowerText)) {
        matches += 3;
    }

    return matches;
}

// ============================================================
// Feedback Handler (Fixes B7 — uses data-log-id attribute)
// ============================================================
window.handleFeedback = function(isHelpful, questionText, answerText, department, btnElement) {
    // FIX B7: Read the log ID from the button's data attribute
    const logEntryId = btnElement ? parseInt(btnElement.getAttribute('data-log-id')) : null;

    if (btnElement) {
        btnElement.closest('.feedback-btns').style.display = 'none';
        btnElement.closest('.feedback-container').querySelector('.feedback-text').innerText = isHelpful ? 'Thanks for your feedback!' : '';
    }

    const feedbackValue = isHelpful ? 'Helpful' : 'Not Helpful';

    // Update feedback on the specific log entry (not a global variable)
    if (logEntryId) {
        SharePointAPI.updateFeedback(logEntryId, feedbackValue);
    }

    if (isHelpful) {
        // FIX S-6: Replaced external Giphy GIF with CSS-only celebration animation to prevent IP leakage
        const danceHtml = `
            <div class="celebration-bot">
                <div class="celebration-emoji">🎉🤖✨</div>
                <div style="text-align: center; font-weight: 500;">Glad I could help! 😊</div>
            </div>
        `;
        addMessage('', 'bot', danceHtml);

        setTimeout(() => {
            const containers = document.querySelectorAll('.celebration-emoji');
            if (containers.length > 0) {
                containers[containers.length - 1].style.display = 'none';
            }
        }, 4000);
    } else {
        const responseHtml = `
            <div>Sorry about that. Please select a department to connect with support:</div>
            ${getEscalationHtml(questionText)}
        `;
        addMessage('', 'bot', responseHtml);
    }
};

// ============================================================
// MS Teams Escalation Logic (Enhanced Context Transfer)
// ============================================================
function getEscalationHtml(questionText) {
    const safeText = ChatbotUtils.escapeForInlineHandler(questionText);
    const uniqueDepts = [...new Set(departments.map(d => d.department))].sort();
    let optionsHtml = '<option value="" disabled selected>Select Department</option>';
    
    if (uniqueDepts.length === 0) {
        optionsHtml += '<option value="" disabled>No departments configured</option>';
    } else {
        uniqueDepts.forEach(d => {
            const safeD = ChatbotUtils.sanitizeHtml(d);
            optionsHtml += `<option value="${safeD}">${safeD}</option>`;
        });
    }
    
    return `
        <div class="escalate-form">
            <select class="dept-select" style="margin-bottom:0.5rem;" onchange="window.handleDeptSelect(this, '${safeText}')">
                ${optionsHtml}
            </select>
            <div class="agent-select-container" style="display:none; margin-bottom:0.5rem;"></div>
            <div class="teams-link-container"></div>
        </div>
    `;
}

window.handleDeptSelect = function(selectEl, safeText) {
    const dept = selectEl.value;
    const container = selectEl.parentElement;
    const agentContainer = container.querySelector('.agent-select-container');
    const linkContainer = container.querySelector('.teams-link-container');
    
    linkContainer.innerHTML = ''; // clear link
    
    const availableAgents = departments.filter(d => d.department === dept);
    if (availableAgents.length === 0) {
        agentContainer.innerHTML = '<div style="color:#ef4444; font-size:0.85rem; padding: 0.5rem;">No agents currently assigned.</div>';
        agentContainer.style.display = 'block';
        return;
    }
    
    let agentOptions = availableAgents.map(a => {
        const safeName = ChatbotUtils.escapeForInlineHandler(a.name);
        return `<option value="${a.email}" data-name="${safeName}">${a.name} — ${a.shift || 'Available'}</option>`;
    }).join('');
    
    agentContainer.innerHTML = `
        <select class="dept-select" onchange="window.handleAgentSelect(this, '${safeText}', '${ChatbotUtils.escapeForInlineHandler(dept)}')">
            <option value="" disabled selected>Select Support Agent</option>
            ${agentOptions}
        </select>
    `;
    agentContainer.style.display = 'block';
}

window.handleAgentSelect = function(selectEl, questionText, dept) {
    const email = selectEl.value;
    const agentName = selectEl.options[selectEl.selectedIndex].getAttribute('data-name');
    const container = selectEl.parentElement.parentElement.querySelector('.teams-link-container');
    const existingEscalationLog = JSON.parse(sessionStorage.getItem('escalation_context') || 'null');
    
    // Enhanced context transfer — include full support context
    const now = new Date();
    const timeStr = now.toLocaleString('en-IN', { dateStyle: 'medium', timeStyle: 'short' });
    
    // Build recent chat summary (last 5 exchanges)
    const recentHistory = chatHistory.slice(-10);
    let chatSummary = recentHistory.map(m => {
        const role = m.sender === 'user' ? 'User' : 'Bot';
        const msgText = m.isHtml ? '[Rich response]' : m.text;
        return `${role}: ${msgText}`;
    }).join('\n');

    const msg = [
        `🔔 Support Request`,
        `━━━━━━━━━━━━━━━`,
        `👤 User: ${currentUser.name} (${currentUser.tmid})`,
        `📧 Email: ${currentUser.email}`,
        `📋 Issue: "${questionText}"`,
        `💬 Bot Response: No match found`,
        `🕐 Time: ${timeStr}`,
        `━━━━━━━━━━━━━━━`,
        chatSummary ? `Recent Chat:\n${chatSummary}` : ''
    ].filter(Boolean).join('\n');
    
    const encodedMsg = encodeURIComponent(msg);
    
    // MS Teams Deep Link
    const teamsLink = `https://teams.microsoft.com/l/chat/0/0?users=${email}&message=${encodedMsg}`;
    
    container.innerHTML = `<a href="${teamsLink}" target="_blank" class="teams-btn"><i class="fa-solid fa-users"></i> Chat on Teams with ${ChatbotUtils.sanitizeHtml(agentName)}</a>`;
    
    // Store escalation context in sessionStorage for audit trail
    const escalationContext = {
        ...(existingEscalationLog && existingEscalationLog.logId ? { logId: existingEscalationLog.logId } : {}),
        user: currentUser,
        question: questionText,
        agent: { name: agentName, email: email, department: dept },
        chatSummary: chatSummary,
        timestamp: now.toISOString()
    };
    sessionStorage.setItem('escalation_context', JSON.stringify(escalationContext));

    if (existingEscalationLog && existingEscalationLog.logId) {
        SharePointAPI.updateLogEntry(existingEscalationLog.logId, {
            AnswerProvided: `Escalated to ${agentName} (${dept}) via Teams`,
            Status: 'Escalated',
            ChatContext: `Agent: ${agentName} | Dept: ${dept} | ${chatSummary}`
        });
    }
};

// ============================================================
// Search Suggestions (Fixes B2 — uses safe escaping)
// ============================================================
window.showSuggestions = function(text) {
    const container = document.getElementById('suggestions-container');
    if (text.length < 2) {
        container.style.display = 'none';
        return;
    }

    const lower = text.toLowerCase();

    const faqMatches = faqs.filter(f => f.question.toLowerCase().includes(lower) || f.keywords.some(k => k.toLowerCase().includes(lower)))
        .map(f => ({ text: f.question, isRes: false, isDoc: false }));

    const resMatches = resources.filter(r => r.title.toLowerCase().includes(lower) || r.keywords.some(k => k.toLowerCase().includes(lower)))
        .map(r => ({ text: r.title, isRes: true, isDoc: r.type === 'Document' }));

    const combinedMatches = [...resMatches, ...faqMatches].slice(0, 4);

    if (combinedMatches.length > 0) {
        container.innerHTML = combinedMatches.map(m => {
            const safeText = ChatbotUtils.escapeForInlineHandler(m.text);
            const displayText = ChatbotUtils.sanitizeHtml(m.text);
            return `
            <div class="suggestion-item" onclick="handleSend('${safeText}')">
                <i class="fa-solid ${m.isRes ? (m.isDoc ? 'fa-file-pdf' : 'fa-link') : 'fa-magnifying-glass'}"></i> ${displayText}
            </div>
        `}).join('');
        container.style.display = 'block';
    } else {
        container.style.display = 'none';
    }
}
