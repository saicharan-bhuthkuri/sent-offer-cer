document.addEventListener('DOMContentLoaded', () => {
    const form = document.getElementById('student-registration-form');
    const applyCertificateCheckbox = document.getElementById('apply-certificate');
    const applyOfferCheckbox = document.getElementById('apply-offer');
    const certificateSection = document.getElementById('certificate-details-section');
    const offerSection = document.getElementById('offer-details-section');
    const submitBtn = document.getElementById('submit-btn');

    // 1. Dynamic visibility toggle
    applyCertificateCheckbox.addEventListener('change', () => {
        if (applyCertificateCheckbox.checked) {
            certificateSection.classList.remove('hidden');
            document.getElementById('event-name').setAttribute('required', 'true');
            document.getElementById('event-date').setAttribute('required', 'true');
        } else {
            certificateSection.classList.add('hidden');
            document.getElementById('event-name').removeAttribute('required');
            document.getElementById('event-date').removeAttribute('required');
            clearErrorsForSection(certificateSection);
        }
        clearCheckboxError();
    });

    applyOfferCheckbox.addEventListener('change', () => {
        if (applyOfferCheckbox.checked) {
            offerSection.classList.remove('hidden');
            document.getElementById('year-branch').setAttribute('required', 'true');
            document.getElementById('department-name').setAttribute('required', 'true');
        } else {
            offerSection.classList.add('hidden');
            document.getElementById('year-branch').removeAttribute('required');
            document.getElementById('department-name').removeAttribute('required');
            clearErrorsForSection(offerSection);
        }
        clearCheckboxError();
    });

    // Helper to clear validation errors in hidden sections
    function clearErrorsForSection(section) {
        const inputs = section.querySelectorAll('input');
        inputs.forEach(input => {
            input.value = '';
            const errorSpan = document.getElementById(`${input.id}-error`);
            if (errorSpan) errorSpan.textContent = '';
            input.classList.remove('invalid');
        });
    }

    function clearCheckboxError() {
        const errorSpan = document.getElementById('checkboxes-error');
        if (errorSpan) errorSpan.textContent = '';
    }

    // 2. Client-side Form Validation
    function validateForm() {
        let isValid = true;

        // Reset errors
        const errorSpans = document.querySelectorAll('.error-msg');
        errorSpans.forEach(span => span.textContent = '');
        const inputs = form.querySelectorAll('input');
        inputs.forEach(input => input.classList.remove('invalid'));

        // Name Validation
        const nameInput = document.getElementById('student-name');
        if (!nameInput.value.trim()) {
            showError('student-name', 'Full Name is required');
            isValid = false;
        }

        // Email Validation
        const emailInput = document.getElementById('student-email');
        const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
        if (!emailInput.value.trim()) {
            showError('student-email', 'Email Address is required');
            isValid = false;
        } else if (!emailRegex.test(emailInput.value.trim())) {
            showError('student-email', 'Please enter a valid email address');
            isValid = false;
        }

        // Checkbox Validation (Must choose at least one)
        if (!applyCertificateCheckbox.checked && !applyOfferCheckbox.checked) {
            const checkboxError = document.getElementById('checkboxes-error');
            checkboxError.textContent = 'Please select at least one document type (Certificate or Offer Letter) to apply';
            isValid = false;
        }

        // Dynamic Certificate Fields Validation
        if (applyCertificateCheckbox.checked) {
            const eventNameInput = document.getElementById('event-name');
            const eventDateInput = document.getElementById('event-date');
            
            if (!eventNameInput.value.trim()) {
                showError('event-name', 'Event Name is required for certificate requests');
                isValid = false;
            }
            if (!eventDateInput.value.trim()) {
                showError('event-date', 'Event Date is required for certificate requests');
                isValid = false;
            }
        }

        // Dynamic Offer Letter Fields Validation
        if (applyOfferCheckbox.checked) {
            const yearBranchInput = document.getElementById('year-branch');
            const deptNameInput = document.getElementById('department-name');
            
            if (!yearBranchInput.value.trim()) {
                showError('year-branch', 'Year & Branch is required for offer letter requests');
                isValid = false;
            }
            if (!deptNameInput.value.trim()) {
                showError('department-name', 'Department Name is required for offer letter requests');
                isValid = false;
            }
        }

        return isValid;
    }

    function showError(inputId, message) {
        const input = document.getElementById(inputId);
        input.classList.add('invalid');
        const errorSpan = document.getElementById(`${inputId}-error`);
        if (errorSpan) {
            errorSpan.textContent = message;
        }
    }

    // 3. Form Submission Handler
    form.addEventListener('submit', async (e) => {
        e.preventDefault();

        if (!validateForm()) {
            showToast('Please correct the validation errors in the form.', 'error');
            return;
        }

        // Build Payload
        const payload = {
            name: document.getElementById('student-name').value.trim(),
            email: document.getElementById('student-email').value.trim(),
            apply_certificate: applyCertificateCheckbox.checked,
            apply_offer: applyOfferCheckbox.checked
        };

        if (payload.apply_certificate) {
            payload.event_name = document.getElementById('event-name').value.trim();
            payload.event_date = document.getElementById('event-date').value.trim();
        }

        if (payload.apply_offer) {
            payload.year_branch = document.getElementById('year-branch').value.trim();
            payload.department = document.getElementById('department-name').value.trim();
        }

        // Disable Button and show loading
        submitBtn.disabled = true;
        submitBtn.textContent = 'Submitting Registration...';

        try {
            const response = await fetch('/api/register', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify(payload)
            });

            const result = await response.json();

            if (response.ok) {
                showToast('Registration submitted successfully! You will receive an email once approved.', 'success');
                form.reset();
                // Trigger change events to hide sections and reset state
                applyCertificateCheckbox.dispatchEvent(new Event('change'));
                applyOfferCheckbox.dispatchEvent(new Event('change'));
            } else {
                showToast(result.detail || 'An error occurred during submission. Please try again.', 'error');
            }
        } catch (error) {
            console.error('Submission error:', error);
            showToast('Unable to connect to server. Please check your internet connection and try again.', 'error');
        } finally {
            submitBtn.disabled = false;
            submitBtn.textContent = 'Submit Application';
        }
    });

    // 4. Toast Alerts System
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
});
