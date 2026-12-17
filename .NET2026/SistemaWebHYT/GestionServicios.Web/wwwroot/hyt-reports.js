// Firma: FRANCO LARA - 03/11/2026 | Impresión de reporte HTML.
// Firma: FRANCO LARA - 05/11/2026 | Actualiza filtros de reporte.
// Firma: FRANCO LARA - 06/11/2026 | Cambiar fuente limpia estado dependiente y vuelve a consultar; conserva búsqueda y fechas.
// Firma: FRANCO LARA | Create date: 10/12/2026 | Conserva el estado de subida pendiente entre los reportes que lo admiten.
const reportKind=document.querySelector('#report-kind');
reportKind?.addEventListener('change', () => {
    const form = reportKind.form;
    const state = form.elements.namedItem('state');
    const supportsUpload = reportKind.selectedOptions[0]?.dataset.platformUploadFilter?.toLowerCase() === 'true';
    if (!supportsUpload || state.value !== state.dataset.pendingUploadState) state.value = '';
    for (const name of ['pendingOrder', 'pendingConfirmation', 'pendingInvoice']) {
        const input = form.elements.namedItem(name);
        if (input) input.checked = false;
    }
    form.requestSubmit();
});

// Firma: FRANCO LARA | Create date: 04/12/2026 | Recuerda las filas desmarcadas del Cuadro de envío entre páginas de los mismos filtros.
const dispatchPrint = document.querySelector('[data-dispatch-print]');
if (dispatchPrint) {
    const exclusions = dispatchPrint.elements.namedItem('excludedIds');
    const storageKey = 'hyt.dispatch.excluded:' + dispatchPrint.dataset.selectionKey;
    const excluded = new Set();
    try {
        for (const id of (sessionStorage.getItem(storageKey) ?? '').split(',').filter(Boolean))
            excluded.add(id);
    } catch {
        // La selección de esta página funciona aunque el navegador bloquee el almacenamiento.
    }
    function updateExclusions() {
        exclusions.value = [...excluded].join(',');
        try {
            if (exclusions.value) sessionStorage.setItem(storageKey, exclusions.value);
            else sessionStorage.removeItem(storageKey);
        } catch {
            // El formulario aún lleva la selección actual.
        }
    }
    for (const checkbox of document.querySelectorAll('[data-dispatch-row]')) {
        checkbox.checked = !excluded.has(checkbox.value);
        checkbox.addEventListener('change', () => {
            if (checkbox.checked) excluded.delete(checkbox.value);
            else excluded.add(checkbox.value);
            updateExclusions();
        });
    }
    updateExclusions();
}
