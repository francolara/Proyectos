// Firma: FRANCO LARA | Create date: 13/12/2026 | Propone el nombre editable en Guardar como, separa la marca de OC de la paginación y amplía la marca de la guía.
// Firma: FRANCO LARA | Create date: 10/12/2026 | Inicializa el visor en su pestaña y conserva la posición de las marcas al ajustar el zoom.
// Firma: FRANCO LARA | Create date: 15/12/2026 | Muestra el nombre completo en el orden de páginas y anuncia el modo de marcado.
import { getDocument, GlobalWorkerOptions } from './vendor/pdfjs/pdf.min.mjs';

const vendor = new URL('./vendor/pdfjs/', import.meta.url);
GlobalWorkerOptions.workerSrc = new URL('pdf.worker.min.mjs', vendor).href;
const maximumBytes = 50 * 1024 * 1024;
const minimumZoom = .75;
const maximumZoom = 3;

function textInViewport(items, viewport) {
    return items.filter(item => item.str?.trim()).map(item => {
        const [x, baseline] = viewport.convertToViewportPoint(item.transform[4], item.transform[5]);
        return { text: item.str.trim(), x, baseline, width: item.width, height: item.height };
    });
}

// Only suggest a highlight when the Pos. and Línea headers identify the position column.
function findDetail(display, viewport, position) {
    if (!position) return null;
    const header = display.find(item => /^pos\.?($|\s+l[ií]nea$)/i.test(item.text) && item.x < viewport.width * .2);
    if (!header) return null;
    const combinedHeader = /\s+l[ií]nea$/i.exec(header.text);
    const lineX = combinedHeader
        ? header.x + header.width * (combinedHeader.index + 1) / header.text.length
        : display.find(item => /^l[ií]nea$/i.test(item.text) &&
            item.x > header.x && item.x - header.x < viewport.width * .12 &&
            Math.abs(item.baseline - header.baseline) < 4)?.x;
    if (lineX === undefined) return null;

    const footer = display.filter(item => item.baseline > header.baseline && /^(observaciones|totales)\s*:?[\s]*$/i.test(item.text))
        .reduce((limit, item) => Math.min(limit, item.baseline - item.height), viewport.height);
    const rows = display.filter(item => item.baseline > header.baseline + 5 && item.baseline < footer &&
        item.x >= header.x - 4 && item.x + item.width / 2 < lineX + 2 && /^[\p{L}\p{N}][\p{L}\p{N}-]*$/u.test(item.text));
    const normalize = value => value.toUpperCase().replace(/^0+(?=\d+$)/, '');
    const matches = rows.filter(item => normalize(item.text) === normalize(position));
    if (matches.length !== 1) return null;

    const first = matches[0];
    const next = rows.filter(item => item.baseline > first.baseline + 4)
        .reduce((limit, item) => Math.min(limit, item.baseline - item.height), footer);
    const text = display.filter(item => item.x >= header.x - 4 && item.baseline >= first.baseline - 3 && item.baseline < next);
    if (text.length < 3) return null;
    const left = Math.max(0, Math.min(...text.map(item => item.x)) - 2);
    const top = Math.max(0, Math.min(...text.map(item => item.baseline - item.height)) - 2);
    const right = Math.min(viewport.width, Math.max(...text.map(item => item.x + item.width)) + 2);
    const bottom = Math.min(viewport.height, Math.max(...text.map(item => item.baseline)) + 3);
    return [left, top, right - left, bottom - top];
}

function labelFor(root, entry, viewport, display) {
    const upper = entry.file.kind === 'order';
    const text = upper ? root.dataset.orderMark : root.dataset.guideMark;
    if (!text) return null;

    const x = viewport.width * (upper ? .60 : .08);
    let right = viewport.width * (upper ? .85 : .92);
    if (upper) {
        const pagination = display.find(item => /^p[aá]gina\b/i.test(item.text) &&
            item.x > viewport.width * .68 && item.baseline < viewport.height * .06);
        if (pagination) right = Math.min(right, pagination.x - viewport.width * .015);
    }

    const width = right - x;
    const scale = upper ? 1 : viewport.width / 600;
    const padding = 4 * scale;
    const size = Math.min((upper ? 11 : 18) * scale, Math.max(6, (width - 2 * padding) / (text.length * .56)));
    const height = size + 6 * scale;
    const y = upper ? 3 : viewport.height - height - padding;
    return { text, x, y, width, size, padding, height, baseline: y + size + scale, align: upper ? 'right' : 'center' };
}

function initialize(root) {
    const name = root.querySelector('[data-packet-name]');
    const list = root.querySelector('[data-packet-selection]');
    const empty = root.querySelector('[data-packet-empty]');
    const canvas = root.querySelector('[data-packet-preview]');
    const paper = root.querySelector('[data-packet-paper]');
    const tools = root.querySelector('[data-packet-tools]');
    const markTools = root.querySelector('[data-packet-mark-tools]');
    const zoomIn = root.querySelector('[data-packet-zoom-in]');
    const zoomOut = root.querySelector('[data-packet-zoom-out]');
    const zoomValue = root.querySelector('[data-packet-zoom-value]');
    const zoomFit = root.querySelector('[data-packet-zoom-fit]');
    const highlight = root.querySelector('[data-packet-highlight]');
    const clear = root.querySelector('[data-packet-clear]');
    const title = root.querySelector('[data-packet-page-title]');
    const note = root.querySelector('[data-packet-page-note]');
    const download = root.querySelector('[data-packet-download]');
    const status = root.querySelector('[data-packet-status]');
    const error = root.querySelector('[data-packet-error]');
    const selected = [];
    const lifetime = new AbortController();
    const sources = new Map();
    let active, rendered, renderTask, worker, renderVersion = 0, firstCorner, marking = false, busy = false;
    let remainingBytes = maximumBytes;
    let zoom = 1;

    const sizeObserver = new ResizeObserver(() => {
        if (rendered) sizeCanvas(rendered.detail.viewport);
    });
    sizeObserver.observe(paper);

    window.addEventListener('pagehide', event => {
        if (event.persisted) return;
        sizeObserver.disconnect();
        lifetime.abort();
        renderTask?.cancel();
        worker?.terminate();
        for (const file of sources.values()) void file.task?.destroy().catch(() => {});
    });

    function report(message = '') {
        error.textContent = message;
        error.hidden = !message;
    }

    function makeButton(text, callback, className = 'hyt-button-secondary') {
        const button = document.createElement('button');
        button.type = 'button';
        button.className = className;
        button.textContent = text;
        button.addEventListener('click', callback);
        return button;
    }

    function previewButton(entry, text) {
        const button = makeButton(text, () => void preview(entry), 'hyt-button-secondary hyt-packet-preview-button');
        button.title = text;
        button.setAttribute('aria-current', String(active === entry));
        return button;
    }

    function renderSelection(focusIndex, action) {
        list.replaceChildren(...selected.map((entry, index) => {
            const item = document.createElement('li');
            const row = document.createElement('div');
            row.className = 'hyt-packet-page-actions';
            const label = entry.file.kind === 'order' ? 'OC' : 'Guía';
            const description = `${label} · ${entry.file.name} · pág. ${entry.number}`;
            const openPage = previewButton(entry, description);
            const filename = document.createElement('span');
            filename.textContent = entry.file.name;
            const pageNumber = document.createElement('small');
            pageNumber.textContent = `${label} · Página ${entry.number}`;
            openPage.replaceChildren(filename, pageNumber);
            const up = makeButton('↑', () => move(index, -1));
            const down = makeButton('↓', () => move(index, 1));
            up.title = 'Subir ' + description;
            down.title = 'Bajar ' + description;
            up.setAttribute('aria-label', up.title);
            down.setAttribute('aria-label', down.title);
            up.disabled = index === 0 || busy;
            down.disabled = index === selected.length - 1 || busy;
            row.append(openPage, up, down);
            item.append(row);
            return item;
        }));
        if (focusIndex !== undefined) {
            const buttons = list.children[focusIndex]?.querySelectorAll('button');
            (buttons?.[action]?.disabled ? buttons[0] : buttons?.[action])?.focus();
        }
        empty.hidden = selected.length > 0;
        download.disabled = busy || selected.length === 0;
    }

    function move(index, delta) {
        const target = index + delta;
        [selected[index], selected[target]] = [selected[target], selected[index]];
        renderSelection(target, delta < 0 ? 1 : 2);
    }

    async function details(entry) {
        entry.pageDetails ??= (async () => {
            const page = await entry.file.pdf.getPage(entry.number);
            const viewport = page.getViewport({ scale: 1 });
            let display = [];
            if (entry.file.kind === 'order') {
                const content = await page.getTextContent().catch(() => null);
                if (content) display = textInViewport(content.items, viewport);
            }
            const suggested = findDetail(display, viewport, root.dataset.position);
            return { page, viewport, suggested, label: labelFor(root, entry, viewport, display) };
        })();
        return entry.pageDetails;
    }

    function mark(entry, detail) {
        return entry.detailMark === undefined ? detail.suggested : entry.detailMark;
    }

    function paint() {
        if (!rendered) return;
        const { entry, detail, bitmap } = rendered;
        const context = canvas.getContext('2d');
        context.setTransform(1, 0, 0, 1, 0, 0);
        context.drawImage(bitmap, 0, 0);
        context.scale(canvas.width / detail.viewport.width, canvas.height / detail.viewport.height);
        const area = mark(entry, detail);
        if (area) {
            context.fillStyle = 'rgba(255, 236, 73, .35)';
            context.fillRect(...area);
        }

        const label = detail.label;
        if (label) {
            context.font = `${label.size}px Helvetica, Arial, sans-serif`;
            const maxWidth = label.width - 2 * label.padding;
            const width = Math.min(context.measureText(label.text).width, maxWidth) + 2 * label.padding;
            const offset = label.align === 'right' ? label.width - width : (label.width - width) / 2;
            const x = label.x + offset;
            context.fillStyle = '#fff6a6';
            context.fillRect(x, label.y, width, label.height);
            context.fillStyle = '#171717';
            context.fillText(label.text, x + label.padding, label.baseline, maxWidth);
        }

        if (firstCorner) {
            context.fillStyle = '#ad1620';
            context.fillRect(firstCorner[0] - 2, firstCorner[1] - 2, 4, 4);
        }
        clear.disabled = busy || !area;
        note.textContent = marking
            ? (firstCorner ? 'Marcado activo. Selecciona la esquina opuesta.' : 'Marcado activo. Selecciona la primera esquina del detalle.')
            : entry.file.kind !== 'order' ? 'Marca de la guía al pie de la página.'
            : entry.detailMark ? 'Detalle marcado manualmente.'
            : area ? 'Posición detectada. Revisa el resaltado antes de descargar.'
            : 'No se encontró una posición para resaltar en esta página. Puedes marcarla manualmente.';
    }

    function setMarking(enabled) {
        marking = enabled;
        firstCorner = undefined;
        highlight.setAttribute('aria-pressed', String(enabled));
        canvas.toggleAttribute('data-marking', enabled);
        paint();
    }

    function sizeCanvas(viewport) {
        const width = Math.min(paper.clientWidth, paper.clientHeight * viewport.width / viewport.height);
        const scale = width * zoom / viewport.width;
        canvas.style.width = `${viewport.width * scale}px`;
        canvas.style.height = `${viewport.height * scale}px`;
        return scale;
    }

    async function renderBitmap(entry, detail) {
        renderTask?.cancel();
        const displayScale = sizeCanvas(detail.viewport);
        const scale = Math.min(displayScale * window.devicePixelRatio,
            3200 / Math.max(detail.viewport.width, detail.viewport.height));
        const viewport = detail.page.getViewport({ scale });
        const bitmap = document.createElement('canvas');
        bitmap.width = Math.ceil(viewport.width);
        bitmap.height = Math.ceil(viewport.height);
        const task = detail.page.render({ canvas: bitmap, viewport });
        renderTask = task;
        try {
            await task.promise;
        } catch (failure) {
            if (task !== renderTask || failure.name === 'RenderingCancelledException') return;
            throw failure;
        }
        if (task !== renderTask || active !== entry || lifetime.signal.aborted) return;
        canvas.width = bitmap.width;
        canvas.height = bitmap.height;
        rendered = { entry, detail, bitmap };
        canvas.hidden = false;
        tools.hidden = false;
        markTools.hidden = entry.file.kind !== 'order';
        paint();
    }

    function setZoom(value) {
        if (!rendered) return;
        const { entry, detail } = rendered;
        const bounds = paper.getBoundingClientRect();
        const centerX = bounds.left + paper.clientWidth / 2;
        const centerY = bounds.top + paper.clientHeight / 2;
        const before = canvas.getBoundingClientRect();
        const x = (centerX - before.left) / before.width;
        const y = (centerY - before.top) / before.height;
        zoom = value;
        zoomValue.textContent = `${Math.round(zoom * 100)} %`;
        zoomIn.disabled = zoom >= maximumZoom;
        zoomOut.disabled = zoom <= minimumZoom;
        sizeCanvas(detail.viewport);
        const after = canvas.getBoundingClientRect();
        paper.scrollBy(after.left + x * after.width - centerX, after.top + y * after.height - centerY);
        void renderBitmap(entry, detail).catch(() => {});
    }

    zoomIn.addEventListener('click', () => setZoom(Math.min(zoom + .25, maximumZoom)));
    zoomOut.addEventListener('click', () => setZoom(Math.max(zoom - .25, minimumZoom)));
    zoomFit.addEventListener('click', () => setZoom(1));

    async function preview(entry) {
        const version = ++renderVersion;
        active = entry;
        rendered = undefined;
        renderTask?.cancel();
        setMarking(false);
        for (const file of sources.values())
            for (const page of file.entries)
                page.button.setAttribute('aria-current', String(page === entry));
        for (const [index, item] of Array.from(list.children).entries())
            item.querySelector('.hyt-packet-preview-button').setAttribute('aria-current', String(selected[index] === entry));
        title.textContent = `${entry.file.name} · Página ${entry.number}`;
        paper.hidden = true;
        canvas.hidden = true;
        tools.hidden = true;
        note.textContent = 'Cargando vista previa…';

        try {
            const detail = await details(entry);
            if (version !== renderVersion || lifetime.signal.aborted) return;
            paper.hidden = false;
            paper.scrollTo(0, 0);
            await renderBitmap(entry, detail);
        } catch {
            if (version === renderVersion && !lifetime.signal.aborted) {
                paper.hidden = true;
                note.textContent = 'No se pudo mostrar esta página.';
            }
        }
    }

    async function loadFile(file, container) {
        container.textContent = 'Cargando PDF…';
        try {
            file.bytes ??= await (async () => {
                const response = await fetch(file.url, { signal: lifetime.signal });
                if (!response.ok || response.redirected) throw new Error('El adjunto ya no está disponible o cambiaron tus permisos.');
                const bytes = await response.arrayBuffer();
                if (bytes.byteLength > remainingBytes) throw new Error('El total de PDF abiertos supera 50 MB. Vuelve a abrir la preparación y carga solo los que necesitas.');
                remainingBytes -= bytes.byteLength;
                return bytes;
            })();
            file.task = getDocument({ data: file.bytes.slice(0), isEvalSupported: false, wasmUrl: new URL('wasm/', vendor).href });
            file.pdf = await file.task.promise;
            if (lifetime.signal.aborted) return;
            for (let number = 1; number <= file.pdf.numPages; number++) {
                const entry = { file, number };
                const checkbox = document.createElement('input');
                checkbox.type = 'checkbox';
                checkbox.disabled = busy;
                checkbox.setAttribute('aria-label', `Incluir página ${number} de ${file.name}`);
                checkbox.addEventListener('change', () => {
                    if (checkbox.checked) {
                        selected.push(entry);
                        renderSelection();
                        void preview(entry);
                    } else {
                        selected.splice(selected.indexOf(entry), 1);
                        renderSelection();
                    }
                });
                const row = document.createElement('div');
                row.className = 'hyt-packet-page-actions';
                entry.checkbox = checkbox;
                entry.button = previewButton(entry, 'Página ' + number);
                row.append(checkbox, entry.button);
                file.entries.push(entry);
                if (number === 1) container.replaceChildren();
                container.append(row);
            }
            if (!file.entries.length) container.textContent = 'El PDF no contiene páginas.';
            if (!active && file.entries.length) void preview(file.entries[0]);
        } catch (failure) {
            if (lifetime.signal.aborted) return;
            container.textContent = failure.name === 'PasswordException' ? 'Este PDF está protegido con contraseña.'
                : failure.name === 'TypeError' || failure.name === 'InvalidPDFException' ? 'No se pudo leer este PDF.'
                : failure.message || 'No se pudo cargar el adjunto.';
        }
    }

    for (const element of root.querySelectorAll('[data-packet-file]')) {
        const file = { ...element.dataset, entries: [] };
        sources.set(element, file);
        function loadOpenFile() {
            if (element.open && !file.loading)
                file.loading = loadFile(file, element.querySelector('[data-packet-file-pages]'));
        }
        element.addEventListener('toggle', loadOpenFile);
        loadOpenFile();
    }

    highlight.addEventListener('click', () => setMarking(!marking));
    clear.addEventListener('click', () => {
        if (!rendered) return;
        rendered.entry.detailMark = null;
        setMarking(false);
    });
    canvas.addEventListener('click', event => {
        if (!marking || busy || !rendered) return;
        const rect = canvas.getBoundingClientRect();
        const { width, height } = rendered.detail.viewport;
        const x = (event.clientX - rect.left) * width / rect.width;
        const y = (event.clientY - rect.top) * height / rect.height;
        if (!firstCorner) {
            firstCorner = [x, y];
            paint();
            return;
        }
        const [a, b] = firstCorner;
        if (Math.abs(a - x) < 2 || Math.abs(b - y) < 2) return;
        rendered.entry.detailMark = [Math.min(x, a), Math.min(y, b), Math.abs(a - x), Math.abs(b - y)];
        setMarking(false);
    });

    function setBusy(value) {
        busy = value;
        highlight.disabled = value;
        clear.disabled = value || !rendered || !mark(rendered.entry, rendered.detail);
        for (const file of sources.values())
            for (const entry of file.entries) entry.checkbox.disabled = value;
        renderSelection();
    }

    download.addEventListener('click', async () => {
        if (busy || !selected.length) return;
        report();
        let filename = name.value.trim().replace(/\.pdf$/i, '').replace(/[<>:"/\\|?*\x00-\x1f]/g, '_').replace(/[. ]+$/, '');
        filename = Array.from(filename).slice(0, 200).join('') || 'Confirmación OC';
        setMarking(false);
        setBusy(true);
        try {
            const destination = await window.hytSaveFile.choosePdfDestination(filename + '.pdf');
            if (!destination || lifetime.signal.aborted) return;
            status.textContent = 'Preparando el PDF…';
            const files = [...new Set(selected.map(entry => entry.file))];
            const pages = await Promise.all(selected.map(async entry => {
                const detail = await details(entry);
                return {
                    file: files.indexOf(entry.file), page: entry.number - 1, detail: mark(entry, detail),
                    label: detail.label, transform: detail.viewport.transform, rotation: detail.viewport.rotation
                };
            }));
            if (lifetime.signal.aborted) return;
            worker = new Worker(root.dataset.workerUrl);
            const bytes = await new Promise((resolve, reject) => {
                lifetime.signal.addEventListener('abort', () => reject(new Error()), { once: true });
                worker.addEventListener('error', () => reject(new Error('No se pudo iniciar la unión de los PDF.')), { once: true });
                worker.addEventListener('message', ({ data }) => data.error
                    ? reject(new Error(data.error)) : resolve(data.bytes), { once: true });
                worker.postMessage({ files: files.map(file => ({ name: file.name, bytes: file.bytes })), pages });
            });
            if (lifetime.signal.aborted) return;
            await window.hytSaveFile.write(destination, new Blob([bytes], { type: 'application/pdf' }));
            status.textContent = destination.write ? 'PDF guardado.' : 'Se inició la descarga del PDF.';
        } catch (failure) {
            if (!lifetime.signal.aborted) {
                status.textContent = '';
                report(failure.message || 'No se pudo generar o guardar el PDF.');
            }
        } finally {
            worker?.terminate();
            worker = undefined;
            if (!lifetime.signal.aborted) {
                setBusy(false);
                download.focus();
            }
        }
    });
}

const packet = document.querySelector('[data-confirmation-packet]');
if (packet) initialize(packet);
