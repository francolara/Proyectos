// Firma: FRANCO LARA - 05/12/2026 | Ayuda de cliente en contactos, reglas visibles del cliente (tipo, documento y condición de pago) y detracción de productos.
import { setDialog } from './adm-ui.js';

const dialog = document.querySelector('#master-lookup');
if (dialog) {
    const searchForm = dialog.querySelector('[data-lookup-search]');
    const rows = dialog.querySelector('[data-lookup-rows]');
    const status = dialog.querySelector('[data-lookup-status]');
    const previous = dialog.querySelector('[data-lookup-prev]');
    const next = dialog.querySelector('[data-lookup-next]');
    let target = null, entity = '', page = 1, busy = false, request = 0;
    function close() { if (!busy) { request++; setDialog(dialog, false); } }
    async function load() {
        const current = ++request;
        busy = true; rows.replaceChildren(); status.textContent = 'Cargando registros…';
        previous.disabled = true; next.disabled = true;
        setDialog(dialog, true, true, close);
        try {
            const parameters = new URLSearchParams({ search: searchForm.elements.search.value, page: String(page) });
            const response = await fetch(`/Maestros/${encodeURIComponent(entity)}/Ayuda?${parameters}`, { headers: { Accept: 'application/json' } });
            if (!response.ok || !response.headers.get('content-type')?.includes('application/json')) throw new Error();
            const data = await response.json();
            if (current !== request) return;
            for (const row of data.rows) {
                const tr = document.createElement('tr');
                for (const text of [row.code, row.description, row.extra ?? '']) {
                    const cell = document.createElement('td'); cell.textContent = text; tr.append(cell);
                }
                const cell = document.createElement('td');
                const button = document.createElement('button'); button.type = 'button'; button.className = 'adm-button-secondary'; button.textContent = 'Seleccionar';
                button.addEventListener('click', () => {
                    target.querySelector('input').value = String(row.id);
                    target.querySelector('[data-reference-label]').textContent = `${row.code} · ${row.description}`;
                    close();
                });
                cell.append(button); tr.append(cell); rows.append(tr);
            }
            status.textContent = data.rows.length ? `${data.total} registros encontrados.` : 'No se encontraron registros.';
            dialog.querySelector('[data-lookup-page]').textContent = `Página ${page} · 20 por página`;
            previous.disabled = page <= 1; next.disabled = page * 20 >= data.total;
        } catch {
            if (current === request) status.textContent = 'No se pudo cargar la ayuda. Vuelve a buscar para reintentar.';
        } finally {
            if (current === request) { busy = false; setDialog(dialog, true, false, close); }
        }
    }
    document.querySelectorAll('[data-open-lookup]').forEach(button => button.addEventListener('click', () => {
        target = button.closest('[data-reference]'); entity = target.dataset.lookup; page = 1; searchForm.reset();
        dialog.querySelector('#lookup-title').textContent = entity === 'clientes' ? 'Seleccionar cliente' : 'Seleccionar registro';
        load();
    }));
    document.querySelectorAll('[data-clear-reference]').forEach(button => button.addEventListener('click', () => {
        const reference = button.closest('[data-reference]');
        reference.querySelector('input').value = '';
        reference.querySelector('[data-reference-label]').textContent = 'Sin seleccionar';
    }));
    dialog.querySelectorAll('[data-close-lookup]').forEach(button => button.addEventListener('click', close));
    searchForm.addEventListener('submit', event => { event.preventDefault(); if (!busy) { page = 1; load(); } });
    previous.addEventListener('click', () => { if (!busy && page > 1) { page--; load(); } });
    next.addEventListener('click', () => { if (!busy) { page++; load(); } });
}

const clientForm = document.querySelector('[data-client-form="true"]');
if (clientForm) {
    const readOnly = clientForm.dataset.readonly === 'true';
    const field = name => clientForm.querySelector(`[name="Fields[${name}]"]`);
    const type = field('TipoEntidad'), documentType = field('TipoIdentificacion'), number = field('NumeroIdentificacion');
    const terms = field('CondicionPago'), days = field('DiasCredito');
    const labels = { RazonSocial: 'Razón social', Nombres: 'Nombres', Apellidos: 'Apellidos' };
    // Una persona jurídica siempre se identifica con RUC; el selector se fija y se envía en un campo oculto.
    const lockedDocument = document.createElement('input');
    lockedDocument.type = 'hidden'; lockedDocument.name = 'Fields[TipoIdentificacion]'; lockedDocument.value = '6';
    function update() {
        const legal = type.value === 'JURIDICA';
        for (const name of Object.keys(labels)) {
            const wrapper = clientForm.querySelector(`[data-field="${name}"]`);
            const input = wrapper.querySelector('input');
            const enabled = name === 'RazonSocial' ? legal : !legal;
            input.disabled = !enabled;
            input.required = enabled && !readOnly;
            wrapper.hidden = !enabled;
            wrapper.querySelector('label').textContent = labels[name] + (enabled && !readOnly ? ' *' : '');
        }
        if (!readOnly) {
            if (legal) { documentType.value = '6'; documentType.disabled = true; documentType.after(lockedDocument); }
            else { documentType.disabled = false; lockedDocument.remove(); }
        }
        const ruc = documentType.value === '6', dni = documentType.value === '1';
        number.inputMode = ruc || dni ? 'numeric' : 'text';
        if (ruc) number.pattern = '(10|15|16|17|20)[0-9]{9}'; else if (dni) number.pattern = '[0-9]{8}'; else number.removeAttribute('pattern');
        number.required = !readOnly && documentType.value !== '0';
        const credit = terms.value === 'CREDITO';
        days.closest('[data-field]').hidden = !credit;
        days.required = credit && !readOnly;
        if (!credit && !readOnly) days.value = '';
    }
    for (const control of [type, documentType, terms]) control.addEventListener('change', update);
    update();
}

const productForm = document.querySelector('form[action$="/Maestros/productos/Guardar"]');
if (productForm) {
    const affected = productForm.querySelector('[name="Fields[AfectoDetraccion]"]');
    const code = productForm.querySelector('[name="Fields[CodigoDetraccion]"]');
    const readOnly = productForm.dataset.readonly === 'true';
    const update = () => {
        const on = affected.value === 'true';
        code.closest('[data-field]').hidden = !on;
        code.required = on && !readOnly;
        if (!on && !readOnly) code.value = '';
    };
    affected.addEventListener('change', update);
    update();
}
