// Firma: FRANCO LARA - 05/12/2026 | Ayuda paginada de clientes y productos para cotizaciones y comprobantes; devuelve el registro elegido.
import { setDialog } from './adm-ui.js';

const dialog = document.querySelector('#commercial-lookup');
let resolve = null, entity = '', page = 1, busy = false, request = 0;

function finish(row) {
    if (busy) return;
    request++; setDialog(dialog, false);
    const done = resolve; resolve = null; done?.(row);
}

async function load() {
    const current = ++request;
    const rows = dialog.querySelector('[data-lookup-rows]'), status = dialog.querySelector('[data-lookup-status]');
    const previous = dialog.querySelector('[data-lookup-prev]'), next = dialog.querySelector('[data-lookup-next]');
    busy = true; rows.replaceChildren(); status.textContent = 'Cargando registros…'; previous.disabled = true; next.disabled = true;
    setDialog(dialog, true, true, () => finish(null));
    try {
        const parameters = new URLSearchParams({ search: dialog.querySelector('[data-lookup-search]').elements.search.value, page: String(page) });
        const response = await fetch(`/Maestros/${encodeURIComponent(entity)}/Ayuda?${parameters}`, { headers: { Accept: 'application/json' } });
        if (!response.ok || !response.headers.get('content-type')?.includes('application/json')) throw new Error();
        const data = await response.json();
        if (current !== request) return;
        for (const row of data.rows) {
            const tr = document.createElement('tr');
            for (const text of [row.code, row.description, row.extra ?? '']) { const cell = document.createElement('td'); cell.textContent = text; tr.append(cell); }
            const cell = document.createElement('td'), button = document.createElement('button');
            button.type = 'button'; button.className = 'adm-button-secondary'; button.textContent = 'Seleccionar';
            button.addEventListener('click', () => { busy = false; finish(row); });
            cell.append(button); tr.append(cell); rows.append(tr);
        }
        status.textContent = data.rows.length ? `${data.total} registros encontrados.` : 'No se encontraron registros activos.';
        dialog.querySelector('[data-lookup-page]').textContent = `Página ${page} · 20 por página`;
        previous.disabled = page <= 1; next.disabled = page * 20 >= data.total;
    } catch {
        if (current === request) status.textContent = 'No se pudo cargar la ayuda. Vuelve a buscar para reintentar.';
    } finally {
        if (current === request) { busy = false; setDialog(dialog, true, false, () => finish(null)); }
    }
}

if (dialog) {
    const search = dialog.querySelector('[data-lookup-search]');
    dialog.querySelectorAll('[data-close-lookup]').forEach(button => button.addEventListener('click', () => finish(null)));
    search.addEventListener('submit', event => { event.preventDefault(); if (!busy) { page = 1; load(); } });
    dialog.querySelector('[data-lookup-prev]').addEventListener('click', () => { if (!busy && page > 1) { page--; load(); } });
    dialog.querySelector('[data-lookup-next]').addEventListener('click', () => { if (!busy) { page++; load(); } });
}

/** Abre la ayuda de una entidad de maestros (clientes, productos) y resuelve con { id, code, description, extra } o null. */
export function lookup(name, title) {
    if (!dialog) return Promise.resolve(null);
    entity = name; page = 1;
    dialog.querySelector('[data-lookup-search]').reset();
    dialog.querySelector('#commercial-lookup-title').textContent = title;
    return new Promise(done => { resolve = done; load(); });
}

/** Contactos activos de un cliente para el selector de atención. */
export async function contacts(clientId) {
    if (!clientId) return [];
    const response = await fetch(`/Maestros/contactos/Ayuda?parentId=${encodeURIComponent(clientId)}`, { headers: { Accept: 'application/json' } });
    if (!response.ok) return [];
    return (await response.json()).rows;
}

export const round2 = value => Math.round((value + Number.EPSILON) * 100) / 100;
export const money = value => round2(value).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
export const number = text => { const value = Number(String(text ?? '').replace(/,/g, '').trim()); return Number.isFinite(value) ? value : 0; };

/** Renumera los nombres Lista[i].Campo de las filas dinámicas para el enlace de modelo MVC. */
export function renumber(container, selector, prefix) {
    container.querySelectorAll(selector).forEach((row, index) => {
        row.querySelectorAll('[data-name]').forEach(field => { field.name = `${prefix}[${index}].${field.dataset.name}`; });
        const label = row.querySelector('[data-item-number]'); if (label) label.textContent = `Ítem ${index + 1}`;
    });
}
