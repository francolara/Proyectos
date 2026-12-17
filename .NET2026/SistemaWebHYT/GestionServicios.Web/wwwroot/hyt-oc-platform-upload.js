// Firma: FRANCO LARA | Create date: 10/12/2026 | Conserva las OC marcadas al paginar el diálogo y arma la selección para el guardado.
const dialog = document.getElementById('document-dialog');
const selections = new WeakMap();
const pendingPages = new WeakSet();

function getSelection(form) {
    if (!selections.has(form)) selections.set(form, new Map());
    return selections.get(form);
}

function renderSelection(form) {
    const selection = getSelection(form);
    const options = Array.from(form.querySelectorAll('[data-platform-id]'));
    const pageToggle = form.querySelector('[data-platform-page]');
    const onPage = options.filter(option => selection.has(option.dataset.platformId)).length;
    for (const option of options) option.checked = selection.has(option.dataset.platformId);
    if (pageToggle) {
        pageToggle.checked = onPage === options.length;
        pageToggle.indeterminate = onPage > 0 && onPage < options.length;
    }
    const count = selection.size;
    form.querySelector('[data-platform-count]').textContent = count === 1 ? '1 seleccionada' : `${count} seleccionadas`;
    form.querySelector('[name=selection]').value = JSON.stringify(
        Array.from(selection, ([Id, Version]) => ({ Id, Version }))
    );
    form.querySelector('[type=submit]').disabled = count === 0;
}

function showError(form, message = '') {
    const error = form.querySelector('[data-platform-error]');
    error.hidden = !message;
    error.textContent = message;
}

dialog?.addEventListener('change', event => {
    const form = event.target.closest('[data-platform-upload]');
    const checkbox = event.target.closest('[data-platform-id], [data-platform-page]');
    if (!form || !checkbox) return;
    const options = checkbox.hasAttribute('data-platform-page')
        ? Array.from(form.querySelectorAll('[data-platform-id]'))
        : [checkbox];
    const selection = getSelection(form);
    const newCount = options.filter(option => !selection.has(option.dataset.platformId)).length;
    const limit = Number(form.dataset.selectionLimit);

    if (checkbox.checked && selection.size + newCount > limit) {
        showError(form, 'Selecciona como máximo ' + limit + ' órdenes por operación.');
    } else {
        showError(form);
        for (const option of options) {
            if (checkbox.checked) selection.set(option.dataset.platformId, selection.get(option.dataset.platformId) ?? option.value);
            else selection.delete(option.dataset.platformId);
        }
    }
    renderSelection(form);
});

dialog?.addEventListener('click', async event => {
    const link = event.target.closest('[data-platform-pager]');
    const form = link?.closest('[data-platform-upload]');
    if (!form) return;
    event.preventDefault();
    if (pendingPages.has(form)) return;
    pendingPages.add(form);
    showError(form);
    try {
        const response = await fetch(link.href);
        if (!response.ok || response.redirected) throw new Error();
        const page = new DOMParser().parseFromString(await response.text(), 'text/html');
        const rows = page.querySelector('[data-platform-rows]');
        if (!rows) throw new Error();
        if (!dialog.open || !form.isConnected || form.dataset.documentBusy === 'true') return;
        form.querySelector('[data-platform-rows]').replaceWith(rows);
        renderSelection(form);
        form.querySelector('[data-platform-page]')?.focus();
    } catch {
        if (dialog.open && form.isConnected) showError(form, 'No se pudo cargar la página. Vuelve a intentarlo.');
    } finally {
        pendingPages.delete(form);
    }
});
