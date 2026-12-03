// Firma: FRANCO LARA | Create date: 02/12/2026 | Actualiza el total del cobro antes de confirmar.
const form = document.querySelector('[data-collection-form]');
if (form) {
    const amounts = [...form.querySelectorAll('[data-collection-amount]')];
    const total = form.querySelector('[data-collection-total]');
    const wholeNumber = new Intl.NumberFormat('en-US');
    form.addEventListener('input', event => {
        if (!event.target.matches('[data-collection-amount]')) return;
        let cents = 0n;
        for (const amount of amounts) {
            const parts = /^(\d+)(?:\.(\d{0,2}))?$/.exec(amount.value);
            if (!parts) {
                total.value = '—';
                return;
            }
            cents += BigInt(parts[1]) * 100n + BigInt((parts[2] ?? '').padEnd(2, '0'));
        }
        total.value = `${wholeNumber.format(cents / 100n)}.${String(cents % 100n).padStart(2, '0')}`;
    });
}
