// Firma: FRANCO LARA - 05/12/2026 | Comprobante: series por tipo, cálculo SUNAT por línea (valor, IGV, importe), detracción y neto pendiente, cuotas, nota de crédito y catálogo de productos.
import { lookup, contacts, round2, money, number, renumber } from './adm-commercial-lookup.js';

const form = document.querySelector('[data-invoice-form]');
if (form) {
    const rate = number(form.dataset.rate);
    const detractions = JSON.parse(form.dataset.detractions || '{}'), series = JSON.parse(form.dataset.series || '[]');
    const items = form.querySelector('[data-items]'), installments = form.querySelector('[data-installments]');
    const type = form.querySelector('[data-type]'), currency = form.querySelector('[data-currency]'), includesTax = form.querySelector('[data-includes-tax]');
    const payment = form.querySelector('[data-payment]'), exchange = form.querySelector('[data-exchange-input]');
    const template = name => document.querySelector(`[data-${name}-template]`).content.firstElementChild.cloneNode(true);
    let net = 0;

    function line(quantity, price, affectation) {
        if (!affectation.startsWith('1')) { const value = round2(quantity * price); return { value, tax: 0, amount: value }; }
        if (includesTax.checked) { const amount = round2(quantity * price); const value = round2(quantity * price / (1 + rate)); return { value, tax: round2(amount - value), amount }; }
        const value = round2(quantity * price); const tax = round2(value * rate); return { value, tax, amount: round2(value + tax) };
    }

    function layout() {
        const note = type.value === '07', invoice = type.value === '01';
        form.querySelector('[data-note-section]').hidden = !note;
        form.querySelectorAll('[data-payment-field]').forEach(field => { field.hidden = note; });
        if (note) payment.value = 'CONTADO';
        form.querySelector('[data-installments-section]').hidden = payment.value !== 'CREDITO';
        form.querySelectorAll('[data-withholding-cell]').forEach(cell => { cell.hidden = !invoice; });
        form.querySelector('[data-exchange-field]').hidden = currency.value !== 'USD';
        form.querySelector('[data-price-label]').textContent = includesTax.checked ? 'Precio unitario (con IGV)' : 'Valor unitario (sin IGV)';
    }

    function fillSeries() {
        const select = form.querySelector('[data-series-select]'), current = select.value || select.dataset.value;
        select.replaceChildren(...series.filter(item => item.tipo === type.value || item.Tipo === type.value)
            .map(item => new Option(item.serie ?? item.Serie, item.serie ?? item.Serie, false, (item.serie ?? item.Serie) === current)));
    }

    function recalc() {
        let taxed = 0, exempt = 0, unaffected = 0, tax = 0, best = null;
        items.querySelectorAll('[data-item]').forEach(row => {
            const affectation = row.querySelector('[data-affectation]').value;
            const result = line(number(row.querySelector('[data-quantity]').value), number(row.querySelector('[data-price]').value), affectation);
            row.querySelector('[data-value]').textContent = money(result.value);
            row.querySelector('[data-tax]').textContent = money(result.tax);
            row.querySelector('[data-amount]').textContent = money(result.amount);
            if (affectation.startsWith('1')) taxed += result.value; else if (affectation.startsWith('2')) exempt += result.value; else unaffected += result.value;
            tax += result.tax;
            const code = row.querySelector('[data-withholding]').value;
            if (code && detractions[code] && (!best || detractions[code].Porcentaje > detractions[best].Porcentaje)) best = code;
        });
        const total = round2(taxed + exempt + unaffected + tax), symbol = currency.value === 'USD' ? 'US$' : 'S/';
        const set = (selector, value) => { form.querySelector(selector).textContent = money(value); };
        set('[data-total-taxed]', taxed); set('[data-total-exempt]', exempt); set('[data-total-unaffected]', unaffected); set('[data-total-tax]', tax);
        form.querySelector('[data-total]').textContent = `${symbol} ${money(total)}`;
        const box = form.querySelector('[data-withholding-box]'), text = form.querySelector('[data-withholding-text]');
        let withheld = 0;
        box.hidden = !(type.value === '01' && best);
        if (type.value === '01' && best) {
            const rule = detractions[best], fx = number(exchange.value) || number(form.dataset.exchange);
            const soles = currency.value === 'PEN' ? total : round2(total * fx);
            if (soles > rule.MontoMinimo) {
                const amount = Math.round(soles * rule.Porcentaje / 100);
                withheld = currency.value === 'PEN' ? amount : round2(amount / (fx || 1));
                text.textContent = `Código ${best} · ${rule.Porcentaje} % · S/ ${money(amount)} a depositar en la cuenta del Banco de la Nación.` +
                    (form.dataset.account ? '' : ' Falta registrar la cuenta de detracciones en Configuración › Facturación electrónica.');
            } else text.textContent = `El total no supera S/ ${money(rule.MontoMinimo)}: no corresponde detracción.`;
        }
        net = round2(total - withheld);
        form.querySelector('[data-net-row]').hidden = payment.value !== 'CREDITO';
        form.querySelector('[data-net]').textContent = `${symbol} ${money(net)}`;
        let sum = 0;
        installments.querySelectorAll('[data-installment-amount]').forEach(input => { sum += number(input.value); });
        const label = form.querySelector('[data-installment-sum]');
        label.textContent = installments.children.length ? `Suma: ${money(sum)} de ${money(net)}` : '';
        label.classList.toggle('adm-quote-warning', installments.children.length > 0 && Math.abs(sum - net) > 0.001);
    }

    const renumberAll = () => { renumber(items, '[data-item]', 'Items'); renumber(installments, '[data-installment]', 'Cuotas'); };

    async function pickProduct(row) {
        const choice = await lookup('productos', 'Seleccionar producto o servicio');
        if (!choice) return;
        const response = await fetch(`/Comercial/Cotizaciones/Producto/${choice.id}`, { headers: { Accept: 'application/json' } });
        if (!response.ok) return;
        const product = await response.json();
        let price = number(product.precio);
        const fx = number(exchange.value) || number(form.dataset.exchange);
        if (product.moneda && product.moneda !== currency.value && fx > 0) price = product.moneda === 'PEN' ? price / fx : price * fx;
        if (product.afectacion?.startsWith('1') && product.incluyeIgv !== includesTax.checked) price = includesTax.checked ? price * (1 + rate) : price / (1 + rate);
        const set = (name, value) => { const field = row.querySelector(`[data-name="${name}"]`); if (field && value != null) field.value = value; };
        set('ProductoId', product.id); set('Codigo', product.codigo); set('Descripcion', product.descripcion); set('UnidadMedida', product.unidad);
        set('AfectacionIGV', product.afectacion); set('CodigoDetraccion', product.detraccion || ''); set('PrecioUnitario', round2(price).toFixed(2));
        recalc();
    }

    const contact = form.querySelector('[data-contact]'), reference = form.querySelector('[data-reference]');
    async function loadContacts(clientId, selected) {
        contact.replaceChildren(new Option('Sin contacto', ''));
        for (const row of await contacts(clientId)) contact.append(new Option(`${row.description}${row.extra ? ' · ' + row.extra : ''}`, row.id, false, String(row.id) === String(selected)));
    }
    async function loadReferences(clientId) {
        if (!clientId) return;
        const response = await fetch(`/Facturacion/Comprobantes/Referencias?clientId=${encodeURIComponent(clientId)}`, { headers: { Accept: 'application/json' } });
        if (!response.ok) return;
        const selected = reference.value || reference.dataset.value;
        reference.replaceChildren(new Option('Selecciona el comprobante', ''), ...(await response.json()).map(item => new Option(item.label, item.id, false, String(item.id) === String(selected))));
    }

    form.addEventListener('click', async event => {
        const button = event.target.closest('button');
        if (!button) return;
        if (button.matches('[data-add-item]')) { items.append(template('item')); renumberAll(); layout(); recalc(); }
        else if (button.matches('[data-remove-item]')) { const row = button.closest('[data-item]'); if (items.children.length > 1) row.remove(); else row.querySelectorAll('input,textarea').forEach(field => { field.value = ''; }); renumberAll(); recalc(); }
        else if (button.matches('[data-add-installment]')) { installments.append(template('installment')); renumberAll(); recalc(); }
        else if (button.matches('[data-remove-row]')) { button.closest('[data-installment]').remove(); renumberAll(); recalc(); }
        else if (button.matches('[data-single-installment]')) {
            installments.replaceChildren(template('installment')); renumberAll();
            const due = form.querySelector('input[name="FechaVencimiento"]')?.value;
            installments.querySelector('[data-name="Monto"]').value = net.toFixed(2);
            if (due) installments.querySelector('[data-name="FechaVencimiento"]').value = due;
            recalc();
        }
        else if (button.matches('[data-pick-product]')) pickProduct(button.closest('[data-item]'));
        else if (button.matches('[data-pick-client]')) {
            const choice = await lookup('clientes', 'Seleccionar cliente');
            if (!choice) return;
            form.querySelector('[data-client-id]').value = choice.id;
            form.querySelector('[data-client-text]').value = form.querySelector('[data-client-label]').textContent = `${choice.code} · ${choice.description}`;
            loadContacts(choice.id, null);
            if (type.value === '07') loadReferences(choice.id);
            if (type.value === '01' && !String(choice.extra ?? '').startsWith('RUC')) form.querySelector('[data-client-label]').textContent += ' — sin RUC: emite una boleta';
        }
    });
    type.addEventListener('change', () => { fillSeries(); layout(); recalc(); if (type.value === '07') loadReferences(form.querySelector('[data-client-id]').value); });
    form.addEventListener('input', recalc);
    form.addEventListener('change', () => { layout(); recalc(); });
    form.addEventListener('submit', renumberAll);
    loadContacts(form.querySelector('[data-client-id]').value, contact.dataset.value);
    renumberAll(); layout(); recalc();
}
