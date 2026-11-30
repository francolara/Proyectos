const reportKind = document.querySelector('[data-report-kind]');
reportKind?.addEventListener('change', () => {
    const url = new URL(reportKind.form.action);
    url.searchParams.set('kind', reportKind.value);
    window.location.assign(url);
});

const regime = document.querySelector('#operational-regime');
const entity = document.querySelector('#operational-entity');
if (regime && entity) {
    regime.addEventListener('change', () => {
        entity.disabled = regime.value === 'ONP' || entity.options.length < 2;
        if (entity.disabled) entity.value = '';
    });
    entity.addEventListener('change', () => {
        if (entity.value) regime.value = 'AFP';
    });
}
