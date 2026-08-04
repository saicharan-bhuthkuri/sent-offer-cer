document.addEventListener('DOMContentLoaded', () => {
    // Switcher elements
    const switchBtns = document.querySelectorAll('.form-switch-btn');
    const formWrappers = document.querySelectorAll('.form-card-wrapper');

    // Form 1: Certificate Elements
    const certForm = document.getElementById('certificate-registration-form');
    const certNameInput = document.getElementById('cert-student-name');
    const certEmailInput = document.getElementById('cert-student-email');
    const certSubmitBtn = document.getElementById('cert-submit-btn');

    // Form 2: Offer Elements
    const offerForm = document.getElementById('offer-registration-form');
    const offerNameInput = document.getElementById('offer-student-name');
    const offerEmailInput = document.getElementById('offer-student-email');
    const offerYearInput = document.getElementById('offer-year-branch');
    const offerDeptInput = document.getElementById('offer-department-name');
    const offerSubmitBtn = document.getElementById('offer-submit-btn');

    // 1. Form Switcher Logic
    switchBtns.forEach(btn => {
        btn.addEventListener('click', () => {
            switchBtns.forEach(b => b.classList.remove('active'));
            formWrappers.forEach(w => w.classList.remove('active'));
            
            btn.classList.add('active');
            const targetId = btn.dataset.form;
            document.getElementById(targetId).classList.add('active');
        });
    });

    // 2. Fetch and Display Active Event
    async function fetchActiveEvent() {
        try {
            const response = await fetch('/api/active-event');
            if (response.ok) {
                const data = await response.json();
                document.getElementById('active-event-name-display').textContent = data.event_name;
                document.getElementById('active-event-date-display').textContent = data.event_date;
            } else {
                document.getElementById('active-event-name-display').textContent = 'Error loading active event';
            }
        } catch (error) {
            console.error('Error fetching active event:', error);
            document.getElementById('active-event-name-display').textContent = 'Error loading active event';
        }
    }
    fetchActiveEvent();

    // Regex for Email Validation
    const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

    // 3. Certificate Form Submission
    certForm.addEventListener('submit', async (e) => {
        e.preventDefault();
        
        // Reset errors
        clearErrors(certForm);
        let isValid = true;

        const name = certNameInput.value.trim();
        const email = certEmailInput.value.trim();

        if (!name) {
            showError('cert-student-name', 'Full Name is required');
            isValid = false;
        }

        if (!email) {
            showError('cert-student-email', 'Email Address is required');
            isValid = false;
        } else if (!emailRegex.test(email)) {
            showError('cert-student-email', 'Please enter a valid email address');
            isValid = false;
        }

        if (!isValid) {
            showToast('Please correct the validation errors in the form.', 'error');
            return;
        }

        // Submit
        certSubmitBtn.disabled = true;
        certSubmitBtn.textContent = 'Submitting Request...';

        const payload = {
            name: name,
            email: email,
            apply_certificate: true,
            apply_offer: false
        };

        try {
            const response = await fetch('/api/register', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(payload)
            });

            const result = await response.json();
            if (response.ok) {
                showToast('Certificate request submitted successfully! Check email when approved.', 'success');
                certForm.reset();
            } else {
                showToast(result.detail || 'Failed to submit registration.', 'error');
            }
        } catch (error) {
            showToast('Connection error. Please try again.', 'error');
        } finally {
            certSubmitBtn.disabled = false;
            certSubmitBtn.textContent = 'Submit Certificate Request';
        }
    });

    // 4. Offer Letter Form Submission
    offerForm.addEventListener('submit', async (e) => {
        e.preventDefault();

        // Reset errors
        clearErrors(offerForm);
        let isValid = true;

        const name = offerNameInput.value.trim();
        const email = offerEmailInput.value.trim();
        const yearBranch = offerYearInput.value.trim();
        const department = offerDeptInput.value.trim();

        if (!name) {
            showError('offer-student-name', 'Full Name is required');
            isValid = false;
        }

        if (!email) {
            showError('offer-student-email', 'Email Address is required');
            isValid = false;
        } else if (!emailRegex.test(email)) {
            showError('offer-student-email', 'Please enter a valid email address');
            isValid = false;
        }

        if (!yearBranch) {
            showError('offer-year-branch', 'Year & Branch is required');
            isValid = false;
        }

        if (!department) {
            showError('offer-department-name', 'Department Name is required');
            isValid = false;
        }

        if (!isValid) {
            showToast('Please correct the validation errors in the form.', 'error');
            return;
        }

        // Submit
        offerSubmitBtn.disabled = true;
        offerSubmitBtn.textContent = 'Submitting Request...';

        const payload = {
            name: name,
            email: email,
            apply_certificate: false,
            apply_offer: true,
            year_branch: yearBranch,
            department: department
        };

        try {
            const response = await fetch('/api/register', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(payload)
            });

            const result = await response.json();
            if (response.ok) {
                showToast('Offer letter request submitted successfully! Check email when approved.', 'success');
                offerForm.reset();
            } else {
                showToast(result.detail || 'Failed to submit registration.', 'error');
            }
        } catch (error) {
            showToast('Connection error. Please try again.', 'error');
        } finally {
            offerSubmitBtn.disabled = false;
            offerSubmitBtn.textContent = 'Submit Offer Letter Request';
        }
    });

    // Helper functions
    function clearErrors(formElement) {
        const errorSpans = formElement.querySelectorAll('.error-msg');
        errorSpans.forEach(span => span.textContent = '');
        const inputs = formElement.querySelectorAll('input');
        inputs.forEach(input => input.classList.remove('invalid'));
    }

    function showError(inputId, message) {
        const input = document.getElementById(inputId);
        input.classList.add('invalid');
        const errorSpan = document.getElementById(`${inputId}-error`);
        if (errorSpan) {
            errorSpan.textContent = message;
        }
    }

    // Toast Alerts System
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

        setTimeout(() => toast.classList.add('visible'), 10);

        toast.querySelector('.toast-close-btn').addEventListener('click', () => {
            removeToast(toast);
        });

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
});
