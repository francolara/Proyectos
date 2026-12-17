// Firma: FRANCO LARA | Create date: 10/12/2026 | Busca y selecciona cliente y tienda con paginación en el diálogo de filtros.
import { setDialog } from './hyt-ui.js';

function initializeFilter(root) {
    const form = root.closest('form');
    const dialog = root.querySelector('dialog');
    const open = root.querySelector('[data-customer-store-open]');
    const field = document.getElementById('customer-store-search');
    const fieldLabel = dialog.querySelector('[data-filter-search-label]');
    const rows = dialog.querySelector('[data-filter-options]');
    const status = dialog.querySelector('[data-filter-status]');
    const clientInput = form.elements.namedItem('clientId');
    const storeInput = form.elements.namedItem('storeId');
    const clientLabel = dialog.querySelector('[data-filter-client]');
    const storeLabel = dialog.querySelector('[data-filter-store]');
    const clientMode = dialog.querySelector('[data-filter-mode="client"]');
    const storeMode = dialog.querySelector('[data-filter-mode="store"]');
    const allStores = dialog.querySelector('[data-filter-all-stores]');
    const previous = dialog.querySelector('[data-filter-previous]');
    const next = dialog.querySelector('[data-filter-next]');
    let client, store, mode, page, timer, request;

    function renderSelection() {
        clientLabel.textContent = client?.name ?? 'Todos';
        storeLabel.textContent = store?.name ?? 'Todas';
        clientMode.setAttribute('aria-pressed', String(mode === 'client'));
        storeMode.setAttribute('aria-pressed', String(mode === 'store'));
        storeMode.disabled = !client;
        allStores.hidden = !store;
    }

    function renderRows(options) {
        const current = mode === 'client' ? client : store;
        rows.replaceChildren(...options.map(option => {
            const row = document.createElement('tr');
            row.insertCell().textContent = option.code;
            row.insertCell().textContent = option.name;
            const select = document.createElement('button');
            select.type = 'button';
            select.className = 'hyt-button-secondary';
            select.textContent = current?.id === option.id ? 'Seleccionado' : 'Elegir';
            select.disabled = current?.id === option.id;
            select.setAttribute('aria-label', select.textContent + ' · ' + option.name);
            select.addEventListener('click', () => {
                if (mode === 'client') {
                    client = option;
                    store = null;
                    changeMode('store');
                } else {
                    store = option;
                    renderSelection();
                    renderRows(options);
                    dialog.querySelector('[data-filter-apply]').focus();
                }
            });
            row.insertCell().append(select);
            return row;
        }));
    }

    async function load() {
        clearTimeout(timer);
        request?.abort();
        const controller = new AbortController();
        request = controller;
        previous.disabled = true;
        next.disabled = true;
        rows.replaceChildren();
        status.textContent = 'Buscando…';

        const url = new URL(root.dataset.optionsUrl, location.href);
        url.searchParams.set('page', String(page));
        url.searchParams.set('search', field.value.trim());
        if (mode === 'store') url.searchParams.set('clientId', client.id);
        try {
            const response = await fetch(url, { signal: controller.signal });
            if (!response.ok || response.redirected) throw new Error();
            const data = await response.json();
            if (controller.signal.aborted || !dialog.open) return;
            renderRows(data.rows);
            status.textContent = data.total === 0 ? 'No se encontraron resultados.' : `${data.total} ${data.total === 1 ? 'resultado' : 'resultados'} · Página ${data.page}`;
            previous.disabled = page <= 1;
            next.disabled = page * 20 >= data.total;
        } catch {
            if (!controller.signal.aborted) status.textContent = 'No se pudo consultar. Vuelve a buscar.';
        }
    }

    function changeMode(value) {
        mode = value;
        page = 1;
        field.value = '';
        fieldLabel.textContent = value === 'client' ? 'Buscar cliente' : 'Buscar tienda';
        field.placeholder = value === 'client' ? 'Código, nombre o documento' : 'Código, nombre o FICO';
        renderSelection();
        field.focus();
        void load();
    }

    function apply() {
        clientInput.value = client?.id ?? '';
        storeInput.value = store?.id ?? '';
        for (const name of ['client', 'store']) {
            const legacy = form.elements.namedItem(name);
            if (legacy) legacy.value = '';
        }
        setDialog(dialog, false);
        form.requestSubmit();
    }

    open.addEventListener('click', () => {
        client = clientInput.value ? { id: clientInput.value, name: clientLabel.dataset.original } : null;
        store = storeInput.value ? { id: storeInput.value, name: storeLabel.dataset.original } : null;
        setDialog(dialog, true);
        changeMode(client ? 'store' : 'client');
    });
    clientLabel.dataset.original = clientLabel.textContent;
    storeLabel.dataset.original = storeLabel.textContent;
    dialog.addEventListener('close', () => {
        clearTimeout(timer);
        request?.abort();
    });
    dialog.addEventListener('keydown', event => {
        if (event.key !== 'Enter' || event.target !== field) return;
        event.preventDefault();
        page = 1;
        void load();
    });
    field.addEventListener('input', () => {
        clearTimeout(timer);
        request?.abort();
        previous.disabled = next.disabled = true;
        rows.replaceChildren();
        status.textContent = 'Buscando…';
        page = 1;
        timer = setTimeout(load, 250);
    });
    clientMode.addEventListener('click', () => changeMode('client'));
    storeMode.addEventListener('click', () => changeMode('store'));
    allStores.addEventListener('click', () => {
        store = null;
        changeMode('store');
    });
    previous.addEventListener('click', () => { page--; void load(); });
    next.addEventListener('click', () => { page++; void load(); });
    dialog.querySelector('[data-filter-apply]').addEventListener('click', apply);
    dialog.querySelector('[data-filter-clear]').addEventListener('click', () => {
        client = store = null;
        apply();
    });
}

for (const root of document.querySelectorAll('[data-customer-store-filter]')) initializeFilter(root);
