document.querySelectorAll('[data-pension-include]').forEach(checkbox => {
    const row = checkbox.closest('tr');
    checkbox.addEventListener('change', () => {
        row.querySelector('[data-pension-due]').required = checkbox.checked;
    });
});

const regime = document.querySelector('#pensions-regime');
const administrator = document.querySelector('#pensions-entity');
if (regime && administrator) {
    administrator.addEventListener('change', () => {
        if (administrator.value) regime.value = 'AFP';
    });
    regime.addEventListener('change', () => {
        administrator.disabled = regime.value === 'ONP' || administrator.options.length < 2;
        if (administrator.disabled) administrator.value = '';
    });
}

const formatter = new Intl.NumberFormat('es-PE', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
document.querySelectorAll('[data-pension-contribution]').forEach(input => {
    input.addEventListener('input', () => {
        const index = input.dataset.pensionContribution;
        const total = document.querySelector(`[data-pension-entity="${index}"] [data-pension-entity-total]`);
        const contributions = document.querySelectorAll(`[data-pension-contribution="${index}"]`);
        const cents = [...contributions].reduce((sum, field) => {
            const value = Number(field.value.replace(',', '.'));
            return sum + (Number.isFinite(value) ? Math.round(value * 100) : 0);
        }, 0);
        total.value = formatter.format(cents / 100);
    });
});
