// ============================================================
// Admin Dashboard — No localStorage, fetches from JSON files
// Uses ChatbotUtils for shared helpers
// ============================================================

// FIX S-1 & S-2: Removed hardcoded ADMIN_PASSWORD. 
// Access control is now handled by checking the currentUser's isAdmin flag in sessionStorage.

document.addEventListener('DOMContentLoaded', () => {
    checkAdminAccess();
});

let faqsData = [];
let usersData = [];
let resourcesData = [];
let logsData = [];
let departmentsData = [];
let deptChartInstance = null;
let resolutionChartInstance = null;

// ============================================================
// Admin Access Check
// ============================================================
async function checkAdminAccess() {
    const savedUser = sessionStorage.getItem('current_user');
    if (savedUser) {
        try {
            const sessionUser = JSON.parse(savedUser);
            const verifiedUser = await SharePointAPI.validateTMID(sessionUser.tmid || sessionUser.id);

            if (verifiedUser && verifiedUser.isAdmin) {
                sessionStorage.setItem('current_user', JSON.stringify(verifiedUser));
                document.getElementById('admin-login-modal').style.display = 'none';
                document.getElementById('admin-dashboard').style.display = 'flex';
                loadAdminData();
                return;
            }
        } catch (error) {
            console.error('Failed to verify admin session:', error);
        }
    }

    sessionStorage.removeItem('current_user');

    // User is not logged in or not an admin
    document.getElementById('admin-login-modal').style.display = 'flex';
    document.getElementById('admin-error').textContent = 'Unauthorized access. You must be an administrator.';
    document.getElementById('admin-error').style.display = 'block';

    // Hide the password input and login button since we aren't using them anymore
    const pwdInput = document.getElementById('admin-pwd');
    const loginBtn = document.getElementById('admin-login-btn');
    if (pwdInput) pwdInput.style.display = 'none';
    if (loginBtn) loginBtn.style.display = 'none';
}

// ============================================================
// Load Data (from JSON files, using shared loader — Fixes R1)
// ============================================================
async function loadAdminData() {
    resourcesData = await ChatbotUtils.loadJSON('resources.json', []);
    departmentsData = await ChatbotUtils.loadJSON('departments.json', []);
    faqsData = await ChatbotUtils.loadJSON('faq.json', []);
    usersData = await ChatbotUtils.loadJSON('users.json', []);

    // Fetch interaction logs from SharePoint (or session fallback)
    try {
        logsData = await SharePointAPI.fetchLogs();
    } catch (e) {
        console.error("Failed to fetch logs", e);
        logsData = [];
    }

    // Calculate live stats from fetched logs
    const total = logsData.length;
    const resolved = logsData.filter(l => l.Status === 'Answered').length;
    const escalated = logsData.filter(l => l.Status === 'Escalated').length;

    document.getElementById('stat-total').innerText = total;
    document.getElementById('stat-resolved').innerText = resolved;
    document.getElementById('stat-escalated').innerText = escalated;

    renderLogs();
    renderFAQs();
    renderUsers();
    renderResources();
    renderDepartments();
    renderCharts(resolved, escalated);
    populateDynamicDropdowns();

    // Show mode indicator
    const mode = SharePointAPI.getMode();
    if (mode === 'localhost') {
        const header = document.querySelector('.admin-header h2');
        if (header) header.innerHTML = '<i class="fa-solid fa-chart-pie"></i> Admin Dashboard <span style="font-size:0.7rem; background:#f59e0b; color:white; padding:0.2rem 0.5rem; border-radius:0.25rem; vertical-align:middle;">LOCALHOST</span>';
    }
}

// ============================================================
// Dynamic Department Dropdown Population (Fixes B8)
// ============================================================
function populateDynamicDropdowns() {
    const uniqueDepts = [...new Set(departmentsData.map(d => d.department))].sort();
    // Add any departments from existing FAQs / resources that aren't in departmentsData
    faqsData.forEach(f => { if (f.department && !uniqueDepts.includes(f.department)) uniqueDepts.push(f.department); });
    resourcesData.forEach(r => { if (r.department && !uniqueDepts.includes(r.department)) uniqueDepts.push(r.department); });
    uniqueDepts.sort();

    const selectors = ['faq-dept', 'resource-dept'];
    selectors.forEach(selectorId => {
        const select = document.getElementById(selectorId);
        if (!select) return;
        const currentVal = select.value;
        select.innerHTML = '';
        uniqueDepts.forEach(dept => {
            const opt = document.createElement('option');
            opt.value = dept;
            opt.textContent = dept;
            select.appendChild(opt);
        });
        // If no departments exist, add defaults
        if (uniqueDepts.length === 0) {
            ['HR', 'IT', 'Finance'].forEach(dept => {
                const opt = document.createElement('option');
                opt.value = dept;
                opt.textContent = dept;
                select.appendChild(opt);
            });
        }
        // Restore selection if still valid
        if (currentVal && [...select.options].some(o => o.value === currentVal)) {
            select.value = currentVal;
        }
    });
}

// ============================================================
// Charts (Fixes B3 — updated parsing for Teams format)
// ============================================================
function renderCharts(resolved, escalated) {
    if (deptChartInstance) deptChartInstance.destroy();
    if (resolutionChartInstance) resolutionChartInstance.destroy();

    // Build department counts from actual logs
    const deptCounts = {};
    logsData.forEach(l => {
        // FIX B3: Parse "Escalated to AgentName (Dept) via Teams" format
        if (l.AnswerProvided && l.AnswerProvided.includes('Escalated to ')) {
            const match = l.AnswerProvided.match(/Escalated to .+?\((.+?)\) via Teams/);
            if (match) {
                const dept = match[1];
                deptCounts[dept] = (deptCounts[dept] || 0) + 1;
            } else {
                // Fallback: try removing old format references
                const dept = l.AnswerProvided
                    .replace('Escalated to ', '')
                    .replace(' via Teams', '')
                    .replace(' via WhatsApp', '');
                deptCounts[dept] = (deptCounts[dept] || 0) + 1;
            }
        } else if (l.Status === 'Answered') {
            deptCounts['Resolved'] = (deptCounts['Resolved'] || 0) + 1;
        }
    });

    const dCtx = document.getElementById('deptChart').getContext('2d');
    deptChartInstance = new Chart(dCtx, {
        type: 'bar',
        data: {
            labels: Object.keys(deptCounts).length ? Object.keys(deptCounts) : ['No Data Yet'],
            datasets: [{
                label: 'Queries',
                data: Object.keys(deptCounts).length ? Object.values(deptCounts) : [0],
                backgroundColor: '#4F46E5',
                borderRadius: 4
            }]
        },
        options: { responsive: true, plugins: { legend: { display: false } } }
    });

    const other = logsData.length - resolved - escalated;
    const rCtx = document.getElementById('resolutionChart').getContext('2d');
    resolutionChartInstance = new Chart(rCtx, {
        type: 'pie',
        data: {
            labels: ['Resolved', 'Escalated', 'Other'],
            datasets: [{
                data: [resolved || 0, escalated || 0, other > 0 ? other : 0],
                backgroundColor: ['#10b981', '#ef4444', '#9ca3af'],
                borderWidth: 0
            }]
        },
        options: { responsive: true, plugins: { legend: { position: 'bottom' } } }
    });
}

// ============================================================
// Tabs
// ============================================================
window.switchTab = function(tabId, event) {
    document.querySelectorAll('.tab-btn').forEach(btn => btn.classList.remove('active'));
    document.querySelectorAll('.tab-content').forEach(tc => tc.classList.remove('active'));

    event.target.classList.add('active');
    document.getElementById(`${tabId}-tab`).classList.add('active');
};

// ============================================================
// Interaction Logs
// ============================================================
function renderLogs() {
    const tbody = document.querySelector('#logs-table tbody');

    if (logsData.length === 0) {
        tbody.innerHTML = `
            <tr>
                <td colspan="7" style="text-align: center; padding: 2rem; color: #6b7280;">
                    <i class="fa-solid fa-cloud" style="font-size: 2rem; color: #4F46E5; display: block; margin-bottom: 0.75rem;"></i>
                    <strong>No interaction logs yet.</strong><br>
                    <span style="font-size: 0.85rem;">Logs will appear here as users interact with the chatbot.<br>Data is stored in the <strong>USER_QUERIES_LOG</strong> SharePoint List.</span>
                </td>
            </tr>
        `;
        return;
    }

    // FIX S-3: Sanitize all log fields before rendering
    tbody.innerHTML = logsData.map(log => `
        <tr>
            <td>${log.Created ? new Date(log.Created).toLocaleString() : (log.timestamp ? new Date(log.timestamp).toLocaleString() : '—')}</td>
            <td>${ChatbotUtils.sanitizeHtml(log.TMID || '—')}</td>
            <td>${ChatbotUtils.sanitizeHtml(log.UserName || '—')}</td>
            <td>${ChatbotUtils.sanitizeHtml(log.Title || '—')}</td>
            <td>${ChatbotUtils.sanitizeHtml(log.AnswerProvided ? log.AnswerProvided.substring(0, 80) + (log.AnswerProvided.length > 80 ? '...' : '') : '—')}</td>
            <td>${log.Status === 'Escalated' ? '<span style="color:#ef4444;">Escalated</span>' : '<span style="color:#10b981;">Answered</span>'}</td>
            <td>${ChatbotUtils.sanitizeHtml(log.Feedback || '—')}</td>
        </tr>
    `).join('');
}

// ============================================================
// FAQ Management (with Featured toggle)
// ============================================================
function renderFAQs() {
    const tbody = document.querySelector('#faqs-table tbody');

    // Count featured
    const featuredCount = faqsData.filter(f => f.featured === true).length;
    const badge = document.getElementById('featured-count-badge');
    if (badge) {
        badge.innerHTML = `<i class="fa-solid fa-star" style="color:#eab308;"></i> ${featuredCount}/5 Featured`;
    }

    // FIX S-3: Sanitize FAQ fields
    tbody.innerHTML = faqsData.map(faq => `
        <tr>
            <td>${faq.id}</td>
            <td>${ChatbotUtils.sanitizeHtml(faq.question)}</td>
            <td>${ChatbotUtils.sanitizeHtml(faq.keywords.join(', '))}</td>
            <td>${ChatbotUtils.sanitizeHtml(faq.department)}</td>
            <td>
                <button class="featured-star ${faq.featured ? 'active' : 'inactive'}" onclick="toggleFeatured(${faq.id})" title="${faq.featured ? 'Unmark as Featured' : 'Mark as Featured'}">
                    ${faq.featured ? '⭐' : '☆'}
                </button>
            </td>
            <td>
                <button class="action-btn" onclick="editFAQ(${faq.id})" title="Edit FAQ"><i class="fa-solid fa-pen"></i></button>
                <button class="action-btn delete" onclick="deleteFAQ(${faq.id})" title="Delete FAQ"><i class="fa-solid fa-trash"></i></button>
            </td>
        </tr>
    `).join('');
}

window.toggleFeatured = function(id) {
    const faq = faqsData.find(f => f.id === id);
    if (!faq) return;

    if (!faq.featured) {
        // Check if we already have 5 featured
        const featuredCount = faqsData.filter(f => f.featured === true).length;
        if (featuredCount >= 5) {
            alert('Maximum 5 FAQs can be featured. Please unmark one first.');
            return;
        }
    }
    faq.featured = !faq.featured;
    renderFAQs();
}

window.deleteFAQ = function(id) {
    if(confirm("Are you sure you want to delete this FAQ? Remember to export and update faq.json on SharePoint.")) {
        faqsData = faqsData.filter(f => f.id !== id);
        renderFAQs();
    }
}

window.editFAQ = function(id) {
    openFAQModal(id);
}

window.openFAQModal = function(id = null) {
    populateDynamicDropdowns(); // Refresh dropdowns each time modal opens
    document.getElementById('faq-modal').style.display = 'flex';
    if (id) {
        document.getElementById('faq-modal-title').innerText = 'Edit FAQ';
        const faq = faqsData.find(f => f.id === id);
        document.getElementById('faq-id').value = faq.id;
        document.getElementById('faq-question').value = faq.question;
        document.getElementById('faq-answer').value = faq.answer;
        document.getElementById('faq-keywords').value = faq.keywords.join(', ');
        document.getElementById('faq-dept').value = faq.department;
        document.getElementById('faq-featured').checked = faq.featured === true;
    } else {
        document.getElementById('faq-modal-title').innerText = 'Add New FAQ';
        document.getElementById('faq-id').value = '';
        document.getElementById('faq-question').value = '';
        document.getElementById('faq-answer').value = '';
        document.getElementById('faq-keywords').value = '';
        document.getElementById('faq-featured').checked = false;
        // Default to first department
        const deptSelect = document.getElementById('faq-dept');
        if (deptSelect.options.length > 0) deptSelect.selectedIndex = 0;
    }
}

window.closeFAQModal = function() {
    document.getElementById('faq-modal').style.display = 'none';
}

window.saveFAQ = function() {
    const id = document.getElementById('faq-id').value;
    const q = document.getElementById('faq-question').value.trim();
    const a = document.getElementById('faq-answer').value.trim();
    const kStr = document.getElementById('faq-keywords').value.trim();
    const d = document.getElementById('faq-dept').value;
    const featured = document.getElementById('faq-featured').checked;

    if (!q || !a) {
        alert("Question and Answer are required.");
        return;
    }

    // Check featured limit for both new FAQs and edits
    if (featured) {
        const featuredCountExcludingCurrent = faqsData.filter(f => f.featured === true && String(f.id) !== String(id)).length;
        if (featuredCountExcludingCurrent >= 5) {
            alert('Maximum 5 FAQs can be featured. Please unmark one first.');
            return;
        }
    }

    const keywordsArray = kStr.split(',').map(k => k.trim()).filter(k => k);

    if (id) {
        const idx = faqsData.findIndex(f => f.id == id);
        if (idx > -1) {
            faqsData[idx] = { id: parseInt(id), question: q, answer: a, keywords: keywordsArray, department: d, featured: featured };
        }
    } else {
        const newId = faqsData.length > 0 ? Math.max(...faqsData.map(f => f.id)) + 1 : 1;
        faqsData.push({ id: newId, question: q, answer: a, keywords: keywordsArray, department: d, featured: featured });
    }

    closeFAQModal();
    renderFAQs();
    alert("FAQ saved in session. Use 'Export FAQs' to download and update faq.json on SharePoint.");
}

// ============================================================
// CSV Export (Unified via ChatbotUtils — Fixes R4)
// ============================================================
window.exportLogs = function() {
    alert("Interaction logs are now stored in SharePoint Excel.\nNavigate to /ChatbotData/ in your SharePoint document library.");
}

window.exportFAQs = function() {
    ChatbotUtils.exportToCsv("faqs.csv", faqsData);
}

// ============================================================
// Bulk FAQ Upload (Uses shared CSV parser — Fixes R3)
// ============================================================
window.handleBulkFAQUpload = function(event) {
    const file = event.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = function(e) {
        const text = e.target.result;
        processFAQCSVText(text);
        event.target.value = '';
    };
    reader.readAsText(file);
}

function processFAQCSVText(text) {
    const lines = text.split(/\r?\n/);
    let addedCount = 0;
    let skippedFeaturedCount = 0;
    
    const validLines = lines.filter(l => l.trim().length > 0);
    const startIndex = ChatbotUtils.getCSVStartIndex(validLines, ['question', 'keywords', 'department']);

    for (let i = startIndex; i < validLines.length; i++) {
        const cols = ChatbotUtils.parseCSVLine(validLines[i]);

        if (cols.length >= 2) {
            let q = cols[0] || '';
            let a = cols[1] || '';
            let kStr = cols[2] || '';
            let d = cols[3] || 'HR';
            let featured = cols[4] ? cols[4].toLowerCase() === 'true' : false;
            
            if (q && a) {
                if (featured) {
                    const featuredCount = faqsData.filter(f => f.featured === true).length;
                    if (featuredCount >= 5) {
                        featured = false;
                        skippedFeaturedCount++;
                    }
                }
                const keywordsArray = kStr.split(',').map(k => k.trim()).filter(k => k);
                const newId = faqsData.length > 0 ? Math.max(...faqsData.map(f => f.id)) + 1 : 1;
                faqsData.push({ id: newId, question: q, answer: a, keywords: keywordsArray, department: d, featured: featured });
                addedCount++;
            }
        }
    }
    
    renderFAQs();
    const featuredNote = skippedFeaturedCount > 0 ? `\n${skippedFeaturedCount} FAQ(s) were imported as non-featured because the 5-featured limit was reached.` : '';
    alert(`Bulk FAQ upload complete! Processed ${addedCount} lines.${featuredNote}\nUse 'Export FAQs' to save and update faq.json on SharePoint.`);
}

// ============================================================
// User Management
// ============================================================
function renderUsers() {
    const tbody = document.querySelector('#users-table tbody');
    // FIX S-3: Sanitize User fields
    tbody.innerHTML = usersData.map(u => `
        <tr>
            <td>${ChatbotUtils.sanitizeHtml(u.id)}</td>
            <td>${ChatbotUtils.sanitizeHtml(u.name)}</td>
            <td>${ChatbotUtils.sanitizeHtml(u.email || `${u.id.toLowerCase()}@company.com`)}</td>
            <td>
                <span style="font-weight:600; color:${u.isAdmin ? '#16a34a' : '#6b7280'};">
                    ${u.isAdmin ? 'Yes' : 'No'}
                </span>
            </td>
            <td>
                <button class="action-btn" onclick="editUser('${ChatbotUtils.escapeForInlineHandler(u.id)}')" title="Edit User"><i class="fa-solid fa-pen"></i></button>
                <button class="action-btn delete" onclick="deleteUser('${ChatbotUtils.escapeForInlineHandler(u.id)}')" title="Delete User"><i class="fa-solid fa-trash"></i></button>
            </td>
        </tr>
    `).join('');
}

window.deleteUser = function(id) {
    if(confirm("Are you sure you want to delete this user? Remember to export and update users.json on SharePoint.")) {
        usersData = usersData.filter(u => u.id !== id);
        renderUsers();
    }
}

window.editUser = function(id) {
    openUserModal(id);
}

window.openUserModal = function(id = null) {
    document.getElementById('user-modal').style.display = 'flex';
    if (id) {
        document.getElementById('user-modal-title').innerText = 'Edit User';
        const user = usersData.find(u => u.id === id);
        document.getElementById('user-original-id').value = user.id;
        document.getElementById('user-id').value = user.id;
        document.getElementById('user-name').value = user.name;
        document.getElementById('user-email').value = user.email || `${user.id.toLowerCase()}@company.com`;
        document.getElementById('user-is-admin').checked = user.isAdmin === true;
    } else {
        document.getElementById('user-modal-title').innerText = 'Add New User';
        document.getElementById('user-original-id').value = '';
        document.getElementById('user-id').value = '';
        document.getElementById('user-name').value = '';
        document.getElementById('user-email').value = '';
        document.getElementById('user-is-admin').checked = false;
    }
}

window.closeUserModal = function() {
    document.getElementById('user-modal').style.display = 'none';
}

window.saveUser = function() {
    const originalId = document.getElementById('user-original-id').value;
    const newId = document.getElementById('user-id').value.trim();
    const newName = document.getElementById('user-name').value.trim();
    const newEmailInput = document.getElementById('user-email').value.trim();
    const isAdmin = document.getElementById('user-is-admin').checked;
    const newEmail = newEmailInput || `${newId.toLowerCase()}@company.com`;

    if (!newId || !newName) {
        alert("TM ID and Name are required.");
        return;
    }

    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(newEmail)) {
        alert("Please enter a valid email address.");
        return;
    }

    if (originalId && originalId.toLowerCase() !== newId.toLowerCase()) {
        if (usersData.some(u => u.id.toLowerCase() === newId.toLowerCase())) {
            alert("A user with this TM ID already exists.");
            return;
        }
    } else if (!originalId) {
        if (usersData.some(u => u.id.toLowerCase() === newId.toLowerCase())) {
            alert("A user with this TM ID already exists.");
            return;
        }
    }

    if (originalId) {
        const idx = usersData.findIndex(u => u.id === originalId);
        if (idx > -1) {
            usersData[idx] = {
                ...usersData[idx],
                id: newId,
                name: newName,
                email: newEmail,
                isAdmin: isAdmin
            };
        }
    } else {
        usersData.push({
            id: newId,
            name: newName,
            email: newEmail,
            isAdmin: isAdmin
        });
    }

    closeUserModal();
    renderUsers();
    alert("User saved in session. Use 'Export CSV' to download and update users.json on SharePoint.");
}

window.exportUsers = function() {
    ChatbotUtils.exportToCsv("users.csv", usersData);
}

// FIX B4: User CSV parser now uses quote-aware parser like FAQ parser
window.handleBulkUpload = function(event) {
    const file = event.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = function(e) {
        const text = e.target.result;
        processCSVText(text);
        event.target.value = '';
    };
    reader.readAsText(file);
}

function processCSVText(text) {
    const lines = text.split(/\r?\n/);
    let addedCount = 0;
    
    const validLines = lines.filter(l => l.trim().length > 0);
    const startIndex = ChatbotUtils.getCSVStartIndex(validLines, ['tmid', 'id', 'name']);

    for (let i = startIndex; i < validLines.length; i++) {
        // FIX B4: Use quote-aware parser instead of naive split
        const cols = ChatbotUtils.parseCSVLine(validLines[i]);
        if (cols.length >= 2) {
            let id = cols[0];
            let name = cols[1];
            let email = cols[2] || `${(id || '').toLowerCase()}@company.com`;
            let isAdmin = cols[3] ? cols[3].toLowerCase() === 'true' : false;
            
            if (id && name) {
                const existingIdx = usersData.findIndex(u => u.id.toLowerCase() === id.toLowerCase());
                if (existingIdx > -1) {
                    usersData[existingIdx].name = name;
                    usersData[existingIdx].email = email;
                    usersData[existingIdx].isAdmin = isAdmin;
                } else {
                    usersData.push({
                        id,
                        name,
                        email,
                        isAdmin
                    });
                    addedCount++;
                }
            }
        }
    }
    
    renderUsers();
    alert(`Bulk upload complete! Processed ${addedCount} lines.\nUse 'Export CSV' to save and update users.json on SharePoint.`);
}

// ============================================================
// Resource Management
// ============================================================
function renderResources() {
    const tbody = document.querySelector('#resources-table tbody');
    // FIX S-3: Sanitize Resource fields
    tbody.innerHTML = resourcesData.map(r => `
        <tr>
            <td>${r.id}</td>
            <td>${ChatbotUtils.sanitizeHtml(r.title)}</td>
            <td><span style="background: ${r.type === 'Document' ? '#eef2ff' : '#f0fdf4'}; color: ${r.type === 'Document' ? '#4f46e5' : '#16a34a'}; padding: 0.2rem 0.5rem; border-radius: 0.25rem; font-size: 0.8rem; font-weight:600;"><i class="fa-solid ${r.type === 'Document' ? 'fa-file-pdf' : 'fa-link'}"></i> ${ChatbotUtils.sanitizeHtml(r.type)}</span></td>
            <td><a href="${ChatbotUtils.sanitizeHtml(r.url)}" target="_blank" style="color:var(--primary); text-decoration:none;">Link <i class="fa-solid fa-up-right-from-square" style="font-size:0.75rem;"></i></a></td>
            <td>${ChatbotUtils.sanitizeHtml(r.department)}</td>
            <td>
                <button class="action-btn" onclick="editResource(${r.id})" title="Edit Resource"><i class="fa-solid fa-pen"></i></button>
                <button class="action-btn delete" onclick="deleteResource(${r.id})" title="Delete Resource"><i class="fa-solid fa-trash"></i></button>
            </td>
        </tr>
    `).join('');
}

window.deleteResource = function(id) {
    if(confirm("Are you sure you want to delete this resource? Remember to export and update resources.json on SharePoint.")) {
        resourcesData = resourcesData.filter(r => r.id !== id);
        renderResources();
    }
}

window.editResource = function(id) {
    openResourceModal(id);
}

window.openResourceModal = function(id = null) {
    populateDynamicDropdowns(); // Refresh dropdowns each time modal opens
    document.getElementById('resource-modal').style.display = 'flex';
    if (id) {
        document.getElementById('resource-modal-title').innerText = 'Edit Resource';
        const resource = resourcesData.find(r => r.id === id);
        document.getElementById('resource-id').value = resource.id;
        document.getElementById('resource-title').value = resource.title;
        document.getElementById('resource-type').value = resource.type;
        document.getElementById('resource-url').value = resource.url || '';
        document.getElementById('resource-keywords').value = resource.keywords.join(', ');
        document.getElementById('resource-dept').value = resource.department;
        
        document.getElementById('resource-file').value = '';
        if (resource.type === 'Document') document.getElementById('document-preview').style.display = 'block';
        else document.getElementById('document-preview').style.display = 'none';
    } else {
        document.getElementById('resource-modal-title').innerText = 'Add New Resource';
        document.getElementById('resource-id').value = '';
        document.getElementById('resource-title').value = '';
        document.getElementById('resource-type').value = 'Document';
        document.getElementById('resource-url').value = '';
        document.getElementById('resource-file').value = '';
        document.getElementById('document-preview').style.display = 'none';
        document.getElementById('resource-keywords').value = '';
        const deptSelect = document.getElementById('resource-dept');
        if (deptSelect.options.length > 0) deptSelect.selectedIndex = 0;
    }
    toggleResourceInput();
}

window.toggleResourceInput = function() {
    const type = document.getElementById('resource-type').value;
    const urlInput = document.getElementById('resource-url');
    const fileInput = document.getElementById('resource-file');
    const label = document.getElementById('resource-url-label');
    
    if (type === 'Document') {
        label.innerText = 'Upload Document';
        urlInput.style.display = 'none';
        fileInput.style.display = 'block';
    } else {
        label.innerText = 'Portal URL';
        urlInput.style.display = 'block';
        fileInput.style.display = 'none';
        document.getElementById('document-preview').style.display = 'none';
    }
}

window.closeResourceModal = function() {
    document.getElementById('resource-modal').style.display = 'none';
}

window.saveResource = function() {
    const id = document.getElementById('resource-id').value;
    const t = document.getElementById('resource-title').value.trim();
    const type = document.getElementById('resource-type').value;
    let url = document.getElementById('resource-url').value.trim();
    const kStr = document.getElementById('resource-keywords').value.trim();
    const d = document.getElementById('resource-dept').value;
    const fileInput = document.getElementById('resource-file');

    if (!t) {
        alert("Title is required."); return;
    }

    if (type === 'Document' && fileInput.files.length > 0) {
        const file = fileInput.files[0];
        if (file.size > 2 * 1024 * 1024) {
            alert("Warning: PDF is larger than 2MB. Consider hosting the file directly on SharePoint and linking to it.");
        }
        const reader = new FileReader();
        reader.onload = function(e) {
            finishSaveResource(id, t, type, e.target.result, kStr, d);
        };
        reader.readAsDataURL(file);
    } else {
        if (type === 'Document' && id) {
            const existing = resourcesData.find(r => r.id == id);
            url = existing ? existing.url : '';
        } else if (type === 'Document' && !id && !fileInput.files.length) {
            alert("Please upload a PDF document."); return;
        } else if (type === 'Link' && !url) {
            alert("Portal URL is required."); return;
        }
        finishSaveResource(id, t, type, url, kStr, d);
    }
}

function finishSaveResource(id, t, type, url, kStr, d) {
    const keywordsArray = kStr.split(',').map(k => k.trim()).filter(k => k);
    if (id) {
        const idx = resourcesData.findIndex(r => r.id == id);
        if (idx > -1) {
            resourcesData[idx] = { id: parseInt(id), title: t, type: type, url: url, keywords: keywordsArray, department: d };
        }
    } else {
        const newId = resourcesData.length > 0 ? Math.max(...resourcesData.map(r => r.id)) + 1 : 1;
        resourcesData.push({ id: newId, title: t, type: type, url: url, keywords: keywordsArray, department: d });
    }
    closeResourceModal();
    renderResources();
    alert("Resource saved in session. Use 'Export CSV' to download and update resources.json on SharePoint.");
}

window.exportResources = function() {
    ChatbotUtils.exportToCsv("resources.csv", resourcesData);
}

// Bulk Resource Upload (Uses shared CSV parser — Fixes R3)
window.handleBulkResourceUpload = function(event) {
    const file = event.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = function(e) {
        const text = e.target.result;
        processResourceCSVText(text);
        event.target.value = '';
    };
    reader.readAsText(file);
}

function processResourceCSVText(text) {
    const lines = text.split(/\r?\n/);
    let addedCount = 0;
    
    const validLines = lines.filter(l => l.trim().length > 0);
    const startIndex = ChatbotUtils.getCSVStartIndex(validLines, ['title', 'url', 'type']);

    for (let i = startIndex; i < validLines.length; i++) {
        const cols = ChatbotUtils.parseCSVLine(validLines[i]);

        if (cols.length >= 3) {
            let t = cols[0] || '';
            let type = cols[1] || 'Document';
            if(type.toLowerCase().includes('link')) type = 'Link';
            else type = 'Document';
            let url = cols[2] || '';
            let kStr = cols[3] || '';
            let d = cols[4] || 'HR';
            
            if (t && url) {
                const keywordsArray = kStr.split(',').map(k => k.trim()).filter(k => k);
                const newId = resourcesData.length > 0 ? Math.max(...resourcesData.map(r => r.id)) + 1 : 1;
                resourcesData.push({ id: newId, title: t, type: type, url: url, keywords: keywordsArray, department: d });
                addedCount++;
            }
        }
    }
    
    renderResources();
    alert(`Bulk resource upload complete! Processed ${addedCount} lines.\nUse 'Export CSV' to save and update resources.json on SharePoint.`);
}

// ============================================================
// Departments & Agents Management
// ============================================================
function renderDepartments() {
    const tbody = document.querySelector('#departments-table tbody');
    if (!tbody) return;
    
    if (departmentsData.length === 0) {
        tbody.innerHTML = '<tr><td colspan="5" style="text-align:center; padding: 2rem; color: #6b7280;">No support agents defined. Add one or bulk upload.</td></tr>';
        return;
    }
    
    // FIX S-3: Sanitize Department fields
    tbody.innerHTML = departmentsData.map(agent => `
        <tr>
            <td style="font-weight: 500;">${ChatbotUtils.sanitizeHtml(agent.department)}</td>
            <td>${ChatbotUtils.sanitizeHtml(agent.name)}</td>
            <td>${ChatbotUtils.sanitizeHtml(agent.email)}</td>
            <td><span style="background: #e0e7ff; color: #4338ca; padding: 0.2rem 0.5rem; border-radius: 0.25rem; font-size: 0.85rem;">${ChatbotUtils.sanitizeHtml(agent.shift)}</span></td>
            <td>
                <button class="action-btn edit-btn" onclick="editDeptAgent(${agent.id})"><i class="fa-solid fa-pen"></i></button>
                <button class="action-btn delete-btn" onclick="deleteDeptAgent(${agent.id})"><i class="fa-solid fa-trash"></i></button>
            </td>
        </tr>
    `).join('');
}

window.openDeptModal = function() {
    document.getElementById('edit-dept-id').value = '';
    document.getElementById('dept-name-input').value = '';
    document.getElementById('agent-name-input').value = '';
    document.getElementById('agent-email-input').value = '';
    document.getElementById('agent-shift-input').value = '';
    document.getElementById('dept-error-msg').style.display = 'none';
    document.getElementById('dept-modal-title').innerText = 'Add Support Agent';
    document.getElementById('dept-modal').style.display = 'flex';
}

window.closeDeptModal = function() {
    document.getElementById('dept-modal').style.display = 'none';
}

window.editDeptAgent = function(id) {
    const agent = departmentsData.find(d => d.id == id);
    if (!agent) return;
    
    document.getElementById('edit-dept-id').value = agent.id;
    document.getElementById('dept-name-input').value = agent.department;
    document.getElementById('agent-name-input').value = agent.name;
    document.getElementById('agent-email-input').value = agent.email;
    document.getElementById('agent-shift-input').value = agent.shift || '';
    
    document.getElementById('dept-error-msg').style.display = 'none';
    document.getElementById('dept-modal-title').innerText = 'Edit Support Agent';
    document.getElementById('dept-modal').style.display = 'flex';
}

window.saveDeptAgent = function() {
    const dId = document.getElementById('edit-dept-id').value;
    const dept = document.getElementById('dept-name-input').value.trim();
    const name = document.getElementById('agent-name-input').value.trim();
    const email = document.getElementById('agent-email-input').value.trim();
    const shift = document.getElementById('agent-shift-input').value.trim();
    
    if (!dept || !name || !email || !shift) {
        document.getElementById('dept-error-msg').style.display = 'block';
        return;
    }
    
    if (dId) {
        const idx = departmentsData.findIndex(d => d.id == dId);
        if (idx > -1) {
            departmentsData[idx] = { id: parseInt(dId), department: dept, name: name, email: email, shift: shift };
        }
    } else {
        const newId = Date.now();
        departmentsData.push({ id: newId, department: dept, name: name, email: email, shift: shift });
    }
    
    closeDeptModal();
    renderDepartments();
    populateDynamicDropdowns(); // Re-populate FAQ/Resource dropdowns with new dept
    alert("Agent saved in session. Use 'Export CSV' to download and update departments.json on SharePoint.");
}

window.deleteDeptAgent = function(id) {
    if (confirm("Are you sure you want to remove this agent?")) {
        departmentsData = departmentsData.filter(d => d.id != id);
        renderDepartments();
        populateDynamicDropdowns(); // Re-populate dropdowns after deletion
    }
}

window.exportDepartments = function() {
    ChatbotUtils.exportToCsv("departments.csv", departmentsData);
}

// Bulk Dept Upload (Uses shared CSV parser — Fixes R3, B5)
window.handleBulkDeptUpload = function(event) {
    const file = event.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = function(e) {
        const text = e.target.result;
        const lines = text.split(/\r?\n/);
        let addedCount = 0;
        
        const validLines = lines.filter(l => l.trim().length > 0);
        const startIndex = ChatbotUtils.getCSVStartIndex(validLines, ['department']);

        for (let i = startIndex; i < validLines.length; i++) {
            // FIX R3: Use shared quote-aware parser
            const cols = ChatbotUtils.parseCSVLine(validLines[i]);
            
            // Expected cols from template: Department, TM Name, Email, Shift
            if (cols.length >= 4) {
                const dept = cols[0];
                const name = cols[1];
                const email = cols[2];
                const shift = cols[3];
                
                if (dept && name && email) {
                    departmentsData.push({ id: Date.now() + i, department: dept, name: name, email: email, shift: shift || '' });
                    addedCount++;
                }
            }
        }
        
        renderDepartments();
        populateDynamicDropdowns();
        // FIX B5: Proper newline in alert (was \\n producing literal backslash-n)
        alert(`Bulk upload complete! Processed ${addedCount} agents.\nUse 'Export CSV' to save and update departments.json on SharePoint.`);
        event.target.value = '';
    };
    reader.readAsText(file);
}
