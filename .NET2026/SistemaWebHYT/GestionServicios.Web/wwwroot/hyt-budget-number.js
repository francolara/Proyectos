const preview = document.querySelector('#budget-number-preview');
if (preview) {
    const input = document.getElementById('Next');
    function updatePreview() {
        const value = input.value.replace(/^0+/, '');
        preview.value = /^[0-9]{1,19}$/.test(value) && BigInt(value) >= BigInt(preview.dataset.minimum) && BigInt(value) <= 9223372036854775807n
            ? `${preview.dataset.prefix} ${value.padStart(6, '0')}`
            : '—';
    }
    input.addEventListener('input', updatePreview);
    updatePreview();
}
