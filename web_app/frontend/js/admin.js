document.addEventListener('DOMContentLoaded', () => {
    // Auth elements
    const loginOverlay = document.getElementById('login-overlay');
    const loginForm = document.getElementById('admin-login-form');
    const loginUsernameInput = document.getElementById('login-username');
    const loginPasswordInput = document.getElementById('login-password');
    const loginError = document.getElementById('login-error');
    const loginSubmitBtn = document.getElementById('login-submit-btn');

    // Dashboard elements
    const dashboardContent = document.getElementById('dashboard-content');
    const adminUserDisplay = document.getElementById('admin-user-display');
    const logoutBtn = document.getElementById('logout-btn');
    const refreshBtn = document.getElementById('refresh-btn');

    // Tab and Filter elements
    const tabBtns = document.querySelectorAll('.tab-btn');
    const certsTable = document.getElementById('certificates-table');
    const offersTable = document.getElementById('offers-table');
    const certsTbody = document.getElementById('certificates-tbody');
    const offersTbody = document.getElementById('offers-tbody');
    const searchInput = document.getElementById('search-submissions');
    const statusFilter = document.getElementById('filter-status');
    const emptyState = document.getElementById('empty-state');

    // Overlays
    const processingOverlay = document.getElementById('processing-overlay');
    const processingTitle = document.getElementById('processing-title');
    const processingMessage = document.getElementById('processing-message');

    // Local State
    let token = localStorage.getItem('admin_token');
    let username = localStorage.getItem('admin_username');
    let activeTab = 'certificates'; // 'certificates' or 'offers'
    let certificatesData = [];
    let offersData = [];

    // ==============================================================================
    // INITIALIZATION & AUTHENTICATION
    // ==============================================================================
    if (token) {
        setupDashboardSession();
    } else {
        showLogin();
    }

    function showLogin() {
        loginOverlay.classList.remove('hidden');
        dashboardContent.classList.add('hidden');
        logoutBtn.classList.add('hidden');
    }

    function setupDashboardSession() {
        loginOverlay.classList.add('hidden');
        dashboardContent.classList.remove('hidden');
        logoutBtn.classList.remove('hidden');
        adminUserDisplay.textContent = username || 'admin';
        fetchSubmissions();
        fetchActiveEventSettings();
    }

    // Login Form Handler
    loginForm.addEventListener('submit', async (e) => {
        e.preventDefault();
        loginError.textContent = '';
        loginSubmitBtn.disabled = true;
        loginSubmitBtn.textContent = 'Logging in...';

        const payload = {
            username: loginUsernameInput.value.trim(),
            password: loginPasswordInput.value
        };

        try {
            const response = await fetch('/api/admin/login', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify(payload)
            });

            const data = await response.json();

            if (response.ok) {
                token = data.access_token;
                username = data.username;
                localStorage.setItem('admin_token', token);
                localStorage.setItem('admin_username', username);
                
                loginForm.reset();
                setupDashboardSession();
                showToast('Logged in successfully!', 'success');
            } else {
                loginError.textContent = data.detail || 'Login failed. Invalid username or password.';
                showToast('Login failed. Please check your credentials.', 'error');
            }
        } catch (error) {
            console.error('Login error:', error);
            loginError.textContent = 'Unable to connect to backend server.';
            showToast('Unable to connect to server.', 'error');
        } finally {
            loginSubmitBtn.disabled = false;
            loginSubmitBtn.textContent = 'Login to Dashboard';
        }
    });

    // Logout Handler
    logoutBtn.addEventListener('click', () => {
        localStorage.removeItem('admin_token');
        localStorage.removeItem('admin_username');
        token = null;
        username = null;
        certificatesData = [];
        offersData = [];
        showLogin();
        showToast('Logged out successfully.', 'info');
    });

    // ==============================================================================
    // DATA FETCHING & RENDERING
    // ==============================================================================
    async function fetchSubmissions() {
        try {
            const response = await fetch('/api/admin/submissions', {
                headers: {
                    'Authorization': `Bearer ${token}`
                }
            });

            if (response.status === 401) {
                // Token expired
                logoutBtn.click();
                showToast('Session expired. Please log in again.', 'warning');
                return;
            }

            const data = await response.json();
            if (response.ok) {
                certificatesData = data.certificates || [];
                offersData = data.offers || [];
                renderData();
            } else {
                showToast(data.detail || 'Failed to fetch submissions.', 'error');
            }
        } catch (error) {
            console.error('Fetch error:', error);
            showToast('Error loading submissions. Please check backend connection.', 'error');
        }
    }

    refreshBtn.addEventListener('click', fetchSubmissions);

    // Tab Switching
    tabBtns.forEach(btn => {
        btn.addEventListener('click', () => {
            tabBtns.forEach(b => b.classList.remove('active'));
            btn.classList.add('active');
            activeTab = btn.dataset.tab;

             const titleText = document.getElementById('dashboard-title-text');
             const eventSettingsSection = document.getElementById('event-settings-section');
             if (activeTab === 'certificates') {
                 certsTable.classList.remove('hidden');
                 offersTable.classList.add('hidden');
                 if (eventSettingsSection) eventSettingsSection.classList.remove('hidden');
                 if (titleText) titleText.textContent = 'Participation Certificates';
             } else {
                 certsTable.classList.add('hidden');
                 offersTable.classList.remove('hidden');
                 if (eventSettingsSection) eventSettingsSection.classList.add('hidden');
                 if (titleText) titleText.textContent = 'Coordinator Offer Letters';
             }
             renderData();
        });
    });

    // Filters event listeners
    searchInput.addEventListener('input', renderData);
    statusFilter.addEventListener('change', renderData);

    // Rendering Data
    function renderData() {
        const query = searchInput.value.toLowerCase().trim();
        const statusVal = statusFilter.value;

        if (activeTab === 'certificates') {
            const filteredCerts = certificatesData.filter(item => {
                const matchesSearch = item.name.toLowerCase().includes(query) || 
                                     item.email.toLowerCase().includes(query) || 
                                     item.event_name.toLowerCase().includes(query);
                const matchesStatus = statusVal === 'all' || item.approval_status.toLowerCase() === statusVal;
                return matchesSearch && matchesStatus;
            });

            renderCertificates(filteredCerts);
        } else {
            const filteredOffers = offersData.filter(item => {
                const matchesSearch = item.name.toLowerCase().includes(query) || 
                                     item.email.toLowerCase().includes(query) || 
                                     item.department.toLowerCase().includes(query) ||
                                     item.ref_no.toLowerCase().includes(query);
                const matchesStatus = statusVal === 'all' || item.approval_status.toLowerCase() === statusVal;
                return matchesSearch && matchesStatus;
            });

            renderOffers(filteredOffers);
        }
    }

    function renderCertificates(items) {
        certsTbody.innerHTML = '';
        if (items.length === 0) {
            emptyState.classList.remove('hidden');
            certsTable.classList.add('hidden');
            return;
        }

        emptyState.classList.add('hidden');
        if (activeTab === 'certificates') {
            certsTable.classList.remove('hidden');
        }

        items.forEach(item => {
            const tr = document.createElement('tr');
            
            const isPending = item.approval_status.toLowerCase() === 'pending';
            const actionButtons = isPending ? 
                `<button class="btn btn-sm btn-success approve-cert-btn" data-id="${item.id}">Approve</button>
                 <button class="btn btn-sm btn-danger reject-cert-btn" data-id="${item.id}">Reject</button>` :
                `<span class="action-done">No Actions</span>`;

            tr.innerHTML = `
                <td>${item.id}</td>
                <td><strong>${item.name}</strong></td>
                <td><a href="mailto:${item.email}" class="table-email-link">${item.email}</a></td>
                <td>${item.event_name}</td>
                <td><span class="date-badge">${item.event_date}</span></td>
                <td><span class="status-badge status-${item.approval_status.toLowerCase()}">${item.approval_status}</span></td>
                <td class="text-center actions-cell">${actionButtons}</td>
            `;

            certsTbody.appendChild(tr);
        });

        // Add Event Listeners for Actions
        document.querySelectorAll('.approve-cert-btn').forEach(btn => {
            btn.addEventListener('click', () => approveCertificate(btn.dataset.id));
        });
        document.querySelectorAll('.reject-cert-btn').forEach(btn => {
            btn.addEventListener('click', () => rejectCertificate(btn.dataset.id));
        });
    }

    function renderOffers(items) {
        offersTbody.innerHTML = '';
        if (items.length === 0) {
            emptyState.classList.remove('hidden');
            offersTable.classList.add('hidden');
            return;
        }

        emptyState.classList.add('hidden');
        if (activeTab === 'offers') {
            offersTable.classList.remove('hidden');
        }

        items.forEach(item => {
            const tr = document.createElement('tr');
            
            const isPending = item.approval_status.toLowerCase() === 'pending';
            
            // Reference Number column: Admin can edit it before approval
            const refNoHtml = isPending ? 
                `<input type="text" class="table-input ref-input" id="ref-input-${item.id}" value="${item.ref_no}" title="Edit reference number before approving">` :
                `<code>${item.ref_no}</code>`;

            const actionButtons = isPending ? 
                `<button class="btn btn-sm btn-success approve-offer-btn" data-id="${item.id}">Approve</button>
                 <button class="btn btn-sm btn-danger reject-offer-btn" data-id="${item.id}">Reject</button>` :
                `<span class="action-done">No Actions</span>`;

            tr.innerHTML = `
                <td>${item.id}</td>
                <td><strong>${item.name}</strong></td>
                <td><a href="mailto:${item.email}" class="table-email-link">${item.email}</a></td>
                <td>${refNoHtml}</td>
                <td>${item.year_branch}</td>
                <td>${item.department}</td>
                <td><span class="status-badge status-${item.approval_status.toLowerCase()}">${item.approval_status}</span></td>
                <td class="text-center actions-cell">${actionButtons}</td>
            `;

            offersTbody.appendChild(tr);
        });

        // Add Event Listeners for Actions
        document.querySelectorAll('.approve-offer-btn').forEach(btn => {
            btn.addEventListener('click', () => approveOffer(btn.dataset.id));
        });
        document.querySelectorAll('.reject-offer-btn').forEach(btn => {
            btn.addEventListener('click', () => rejectOffer(btn.dataset.id));
        });
    }

    // ==============================================================================
    // APPROVAL / REJECTION ACTIONS
    // ==============================================================================
    
    // 1. Certificate Approvals
    async function approveCertificate(id) {
        const target = certificatesData.find(c => c.id == id);
        if (!target) return;

        showProcessing('Generating Certificate PDF', `Creating presentation run, converting PPTX to PDF using PowerPoint COM APIs, and mailing certificate to ${target.email}...`);

        try {
            const response = await fetch(`/api/admin/approve-certificate/${id}`, {
                method: 'POST',
                headers: {
                    'Authorization': `Bearer ${token}`
                }
            });

            const result = await response.json();

            if (response.ok) {
                showToast(result.message || 'Certificate approved and emailed successfully!', 'success');
                fetchSubmissions();
            } else {
                showToast(result.detail || 'Failed to generate or deliver certificate.', 'error');
            }
        } catch (error) {
            console.error('Approve certificate error:', error);
            showToast('Network error while processing certificate. Make sure server is running on Windows with PowerPoint.', 'error');
        } finally {
            hideProcessing();
        }
    }

    async function rejectCertificate(id) {
        if (!confirm('Are you sure you want to reject this certificate request?')) return;
        
        try {
            const response = await fetch(`/api/admin/reject-certificate/${id}`, {
                method: 'POST',
                headers: {
                    'Authorization': `Bearer ${token}`
                }
            });

            if (response.ok) {
                showToast('Certificate request rejected.', 'info');
                fetchSubmissions();
            } else {
                const result = await response.json();
                showToast(result.detail || 'Failed to reject certificate.', 'error');
            }
        } catch (error) {
            showToast('Network error while rejecting request.', 'error');
        }
    }

    // 2. Offer Letter Approvals
    async function approveOffer(id) {
        const target = offersData.find(o => o.id == id);
        if (!target) return;

        // Read dynamic edited reference number from the input textbox
        const refInput = document.getElementById(`ref-input-${id}`);
        const refNo = refInput ? refInput.value.trim() : target.ref_no;

        if (!refNo) {
            showToast('Reference Number cannot be empty.', 'warning');
            if (refInput) refInput.classList.add('invalid');
            return;
        }

        showProcessing('Generating Offer Letter PDF', `Creating coordinator document, converting PPTX to PDF via PowerPoint, and emailing appointment letter to ${target.email}...`);

        try {
            const response = await fetch(`/api/admin/approve-offer/${id}`, {
                method: 'POST',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify({
                    ref_no: refNo
                })
            });

            const result = await response.json();

            if (response.ok) {
                showToast(result.message || 'Offer letter approved and emailed successfully!', 'success');
                fetchSubmissions();
            } else {
                showToast(result.detail || 'Failed to generate or deliver offer letter.', 'error');
            }
        } catch (error) {
            console.error('Approve offer error:', error);
            showToast('Network error while processing offer letter. Make sure server is running on Windows with PowerPoint.', 'error');
        } finally {
            hideProcessing();
        }
    }

    async function rejectOffer(id) {
        if (!confirm('Are you sure you want to reject this coordinator offer letter request?')) return;
        
        try {
            const response = await fetch(`/api/admin/reject-offer/${id}`, {
                method: 'POST',
                headers: {
                    'Authorization': `Bearer ${token}`
                }
            });

            if (response.ok) {
                showToast('Offer letter request rejected.', 'info');
                fetchSubmissions();
            } else {
                const result = await response.json();
                showToast(result.detail || 'Failed to reject offer letter.', 'error');
            }
        } catch (error) {
            showToast('Network error while rejecting request.', 'error');
        }
    }

    // ==============================================================================
    // PROCESSING OVERLAYS & TOASTS
    // ==============================================================================
    function showProcessing(title, message) {
        processingTitle.textContent = title;
        processingMessage.textContent = message;
        processingOverlay.classList.remove('hidden');
    }

    function hideProcessing() {
        processingOverlay.classList.add('hidden');
    }

    function showToast(message, type = 'info') {
        const container = document.getElementById('toast-container');
        const toast = document.createElement('div');
        toast.className = `toast toast-${type}`;
        
        let icon = 'ℹ️';
        if (type === 'success') icon = '✅';
        if (type === 'error') icon = '❌';
        if (type === 'warning') icon = '⚠️';

        toast.innerHTML = `
            <span class="toast-icon">${icon}</span>
            <span class="toast-message">${message}</span>
            <button class="toast-close-btn">&times;</button>
        `;

        container.appendChild(toast);

        // Add class to trigger animation
        setTimeout(() => toast.classList.add('visible'), 10);

        // Close on click
        toast.querySelector('.toast-close-btn').addEventListener('click', () => {
            removeToast(toast);
        });

        // Auto remove after 5 seconds
        setTimeout(() => {
            if (toast.parentNode) {
                removeToast(toast);
            }
        }, 5000);
    }

    function removeToast(toast) {
        toast.classList.remove('visible');
        toast.classList.add('hidden-toast');
        setTimeout(() => {
            if (toast.parentNode) {
                toast.remove();
            }
        }, 300);
    }

    // Fetch and bind active event settings for admin configuration
    async function fetchActiveEventSettings() {
        try {
            const response = await fetch('/api/active-event');
            if (response.ok) {
                const data = await response.json();
                const presetEventName = document.getElementById('preset-event-name');
                const presetEventDate = document.getElementById('preset-event-date');
                if (presetEventName) presetEventName.value = data.event_name;
                if (presetEventDate) presetEventDate.value = data.event_date;
            }
        } catch (error) {
            console.error('Error fetching active event settings:', error);
        }
    }

    const eventSettingsForm = document.getElementById('event-settings-form');
    if (eventSettingsForm) {
        eventSettingsForm.addEventListener('submit', async (e) => {
            e.preventDefault();
            const eventName = document.getElementById('preset-event-name').value.trim();
            const eventDate = document.getElementById('preset-event-date').value.trim();
            const saveBtn = document.getElementById('save-settings-btn');

            if (!eventName || !eventDate) {
                showToast('Please fill in both event name and event date.', 'warning');
                return;
            }

            saveBtn.disabled = true;
            saveBtn.textContent = 'Saving presets...';

            try {
                const response = await fetch('/api/admin/active-event', {
                    method: 'POST',
                    headers: {
                        'Authorization': `Bearer ${token}`,
                        'Content-Type': 'application/json'
                    },
                    body: JSON.stringify({
                        event_name: eventName,
                        event_date: eventDate
                    })
                });

                const result = await response.json();
                if (response.ok) {
                    showToast('Active event settings updated successfully!', 'success');
                    fetchSubmissions(); // Refetch to show updated event names
                } else {
                    showToast(result.detail || 'Failed to save event settings.', 'error');
                }
            } catch (error) {
                console.error('Error saving settings:', error);
                showToast('Network error while saving settings.', 'error');
            } finally {
                saveBtn.disabled = false;
                saveBtn.textContent = 'Save Active Event Settings';
            }
        });
    }
});
