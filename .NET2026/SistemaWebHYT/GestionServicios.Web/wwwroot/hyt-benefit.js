const benefitForm = document.querySelector('[data-benefit-form]');
const benefitTotal = benefitForm?.querySelector('[data-benefit-total]');
if (benefitTotal) {
    benefitForm.addEventListener('input', () => {
        let cents = 0;
        for (const row of benefitForm.querySelectorAll('tbody tr')) {
            const included = row.querySelector('[data-benefit-included]')?.checked === true;
            row.dataset.planIncluded = String(included);
            if (!included) continue;
            const amount = Number(row.querySelector('[data-benefit-amount]')?.value.replace(',', '.'));
            if (Number.isFinite(amount)) cents += Math.round(amount * 100);
        }
        benefitTotal.value = new Intl.NumberFormat('es-PE', {
            minimumFractionDigits: 2, maximumFractionDigits: 2
        }).format(cents / 100);
    });
}
