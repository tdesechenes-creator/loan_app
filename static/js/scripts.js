// static/js/scripts.js
document.addEventListener("DOMContentLoaded", function () {
    // Sidebar Toggle
    const toggleButton = document.querySelector('.navbar-toggler');
    const sidebar = document.getElementById('sidebar-wrapper');

    if (toggleButton && sidebar) {
        toggleButton.addEventListener('click', function () {
            sidebar.classList.toggle('show');
        });
    }

    // Phone Number Formatting with Country Code Support
    const phoneInputs = document.querySelectorAll('.phone-input');
    phoneInputs.forEach(input => {
        const inputId = input.id;
        const countryCodeSelect = document.getElementById(`${inputId}_country_code`);
        if (countryCodeSelect) {
            updatePhoneInput(inputId); // Initialize based on country code
            countryCodeSelect.addEventListener('change', () => updatePhoneInput(inputId));
        } else {
            input.addEventListener('input', formatPhoneNumber); // Fallback if no country code
        }
    });

    function updatePhoneInput(inputId) {
        const input = document.getElementById(inputId);
        const countryCode = document.getElementById(`${inputId}_country_code`).value;
        
        // Clear any existing value and remove formatting event listeners
        input.value = '';
        input.classList.remove('border-danger');
        input.removeEventListener('input', formatPhoneNumber);
        input.removeEventListener('input', restrictPlusInput);

        // Do not change the placeholder text; leave it as defined in the HTML
        if (countryCode === '+1') {
            input.addEventListener('input', formatPhoneNumber);
        } else {
            input.addEventListener('input', restrictPlusInput);
        }
    }

    function formatPhoneNumber(e) {
        const input = e.target;
        let value = input.value.replace(/\D/g, '');
        
        if (value.length > 10) value = value.slice(0, 10);
        if (value.startsWith('1')) value = value.slice(1);
        
        if (value.length > 6) {
            input.value = `(${value.slice(0, 3)}) ${value.slice(3, 6)}-${value.slice(6)}`;
        } else if (value.length > 3) {
            input.value = `(${value.slice(0, 3)}) ${value.slice(3)}`;
        } else if (value.length > 0) {
            input.value = `(${value}`;
        } else {
            input.value = '';
        }

        input.classList.toggle('border-danger', value.length > 0 && value.length < 10);
    }

    function restrictPlusInput(e) {
        const input = e.target;
        let value = input.value.replace(/[^0-9]/g, '');
        if (value.startsWith('1')) value = value.slice(1);
        input.value = value;
    }

    // Form Submission Validation (No Alerts)
    const form = document.querySelector('form');
    if (form) {
        form.addEventListener('submit', function (e) {
            let isValid = true;
            phoneInputs.forEach(input => {
                const countryCode = document.getElementById(`${input.id}_country_code`)?.value || '+1';
                const value = input.value.replace(/\D/g, '');
                if (countryCode === '+1' && value && (value.length !== 10 || value.startsWith('1'))) {
                    input.classList.add('border-danger');
                    isValid = false;
                }
            });

            if (!isValid) {
                e.preventDefault(); // Silent refusal
            } else {
                // Combine country code and number
                phoneInputs.forEach(input => {
                    const countryCode = document.getElementById(`${input.id}_country_code`)?.value || '';
                    const value = input.value.replace(/\D/g, '');
                    if (value) {
                        input.value = countryCode + value;
                    }
                });
            }
        });
    }

    // Currency Formatting (unchanged)
    const currencyInputs = document.querySelectorAll('.currency-input');
    currencyInputs.forEach(input => {
        input.addEventListener('input', formatCurrency);
    });

    function formatCurrency(e) {
        let input = e.target.value.replace(/,/g, '').replace(/\D/g, '');
        if (input.length === 0) {
            e.target.value = '';
            return;
        }
        const formatted = parseInt(input, 10).toLocaleString('en-US');
        e.target.value = formatted;
    }
});
