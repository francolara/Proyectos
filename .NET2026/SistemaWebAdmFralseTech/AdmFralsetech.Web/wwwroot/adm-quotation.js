// Firma: FRANCO LARA - 05/12/2026 | Cotización: ítems, hitos y secciones dinámicos, producto del catálogo con conversión de moneda e IGV, contactos del cliente y totales en vivo.
import { lookup, contacts, round2, money, number, renumber } from './adm-commercial-lookup.js';

const form = document.querySelector('[data-quotation-form]');
if (form) {
    const rate = number(form.dataset.rate), exchange = number(form.dataset.exchange);
    const items = form.querySelector('[data-items]'), milestones = form.querySelector('[data-milestones]'), sections = form.querySelector('[data-sections]');
    const includesTax = form.querySelector('[data-includes-tax]'), currency = form.querySelector('[data-currency]');
    const template = name => document.querySelector(`[data-${name}-template]`).content.firstElementChild.cloneNode(true);
    let total = 0;

    function recalc() {
        let taxed = 0, other = 0, optional = 0, withholding = false;
        items.querySelectorAll('[data-item]').forEach(row => {
            const amount = round2(number(row.querySelector('[data-quantity]').value) * number(row.querySelector('[data-price]').value));
            row.querySelector('[data-amount]').textContent = money(amount);
            if (row.querySelector('[data-optional]').checked) { optional += amount; return; }
            if (row.querySelector('[data-affectation]').value.startsWith('1')) taxed += amount; else other += amount;
            if (row.querySelector('[data-name="CodigoDetraccion"]').value) withholding = true;
        });
        let subtotal, tax;
        if (includesTax.checked) { const base = round2(taxed / (1 + rate)); subtotal = base + other; tax = round2(taxed - base); total = round2(taxed + other); }
        else { tax = round2(taxed * rate); subtotal = taxed + other; total = round2(subtotal + tax); }
        form.querySelector('[data-total-subtotal]').textContent = money(subtotal);
        form.querySelector('[data-total-tax]').textContent = money(tax);
        form.querySelector('[data-total]').textContent = `${currency.value === 'USD' ? 'US$' : 'S/'} ${money(total)}`;
        form.querySelector('[data-total-optional]').textContent = money(optional);
        form.querySelector('[data-withholding-note]').hidden = !withholding;
        let sum = 0;
        milestones.querySelectorAll('[data-milestone]').forEach(row => {
            const percent = number(row.querySelector('[data-percent]').value); sum += percent;
            row.querySelector('[data-milestone-amount]').textContent = percent ? money(round2(total * percent / 100)) : '';
        });
        const label = form.querySelector('[data-milestone-sum]');
        label.textContent = milestones.children.length ? `Suma actual: ${Math.round(sum * 100) / 100} %` : '';
        label.classList.toggle('adm-quote-warning', milestones.children.length > 0 && Math.abs(sum - 100) > 0.001);
    }

    function renumberAll() {
        renumber(items, '[data-item]', 'Items'); renumber(milestones, '[data-milestone]', 'Hitos'); renumber(sections, '[data-section]', 'Secciones');
    }

    async function pickProduct(row) {
        const choice = await lookup('productos', 'Seleccionar producto o servicio');
        if (!choice) return;
        const response = await fetch(`/Comercial/Cotizaciones/Producto/${choice.id}`, { headers: { Accept: 'application/json' } });
        if (!response.ok) return;
        const product = await response.json();
        const set = (name, value) => { const field = row.querySelector(`[data-name="${name}"]`); if (field && value !== undefined && value !== null) field.value = value; };
        let price = number(product.precio);
        // El precio del catálogo se ajusta a la moneda y al criterio de IGV de la cotización.
        if (product.moneda && product.moneda !== currency.value && exchange > 0) price = product.moneda === 'PEN' ? price / exchange : price * exchange;
        if (product.afectacion?.startsWith('1') && product.incluyeIgv !== includesTax.checked) price = includesTax.checked ? price * (1 + rate) : price / (1 + rate);
        set('ProductoId', product.id); set('Descripcion', product.descripcion); set('DescripcionLarga', product.descripcionLarga);
        set('UnidadMedida', product.unidad); set('AfectacionIGV', product.afectacion); set('Modalidad', product.modalidad);
        set('CodigoDetraccion', product.detraccion || ''); set('PrecioUnitario', round2(price).toFixed(2));
        row.querySelector('[data-product-label]').textContent = `${product.codigo} · catálogo`;
        recalc();
    }

    form.addEventListener('click', event => {
        const button = event.target.closest('button');
        if (!button) return;
        const item = button.closest('[data-item]');
        if (button.matches('[data-add-item]')) { const row = template('item'); items.append(row); renumberAll(); recalc(); row.querySelector('[data-name="Descripcion"]').focus(); }
        else if (button.matches('[data-add-milestone]')) { milestones.append(template('milestone')); renumberAll(); recalc(); }
        else if (button.matches('[data-add-section]')) { sections.append(template('section')); renumberAll(); }
        else if (button.matches('[data-remove-item]')) { if (items.children.length > 1) item.remove(); else item.querySelectorAll('input:not([type=checkbox]),textarea').forEach(field => { field.value = ''; }); renumberAll(); recalc(); }
        else if (button.matches('[data-remove-row]')) { button.closest('[data-milestone],[data-section]').remove(); renumberAll(); recalc(); }
        else if (button.matches('[data-move]')) {
            const sibling = button.dataset.move === '-1' ? item.previousElementSibling : item.nextElementSibling;
            if (sibling) { button.dataset.move === '-1' ? sibling.before(item) : sibling.after(item); renumberAll(); }
        }
        else if (button.matches('[data-pick-product]')) pickProduct(item);
        else if (button.matches('[data-pick-client]')) pickClient();
    });
    form.addEventListener('input', recalc);
    form.addEventListener('change', recalc);
    form.addEventListener('submit', renumberAll);

    const contact = form.querySelector('[data-contact]');
    async function loadContacts(clientId, selected) {
        contact.replaceChildren(new Option('Sin contacto', ''));
        for (const row of await contacts(clientId)) contact.append(new Option(`${row.description}${row.extra ? ' · ' + row.extra : ''}`, row.id, false, String(row.id) === String(selected)));
    }
    async function pickClient() {
        const choice = await lookup('clientes', 'Seleccionar cliente');
        if (!choice) return;
        form.querySelector('[data-client-id]').value = choice.id;
        form.querySelector('[data-client-text]').value = `${choice.code} · ${choice.description}`;
        form.querySelector('[data-client-label]').textContent = `${choice.code} · ${choice.description}`;
        loadContacts(choice.id, null);
    }
    loadContacts(form.querySelector('[data-client-id]').value, contact.dataset.value);
    renumberAll(); recalc();
}
