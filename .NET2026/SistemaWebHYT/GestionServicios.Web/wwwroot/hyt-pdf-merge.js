// Firma: FRANCO LARA | Create date: 13/12/2026 | Envía el nombre elegido en Unir PDF al diálogo Guardar como.
// Firma: FRANCO LARA | Create date: 10/12/2026 | Permite elegir el destino del PDF unificado.
// Firma: FRANCO LARA | Create date: 08/12/2026 | Ordena los PDF y permite elegir o editar el nombre del archivo descargado.
const utility = document.querySelector("[data-pdf-merge]");
const input = utility.querySelector("input[type=file]");
const list = utility.querySelector("ol");
const outputName = utility.querySelector("[data-pdf-output-name]");
const template = utility.querySelector("template");
const downloadButton = utility.querySelector("[data-pdf-download]");
const error = utility.querySelector("[data-pdf-error]");
const status = utility.querySelector("[data-pdf-status]");
const maximumBytes = 50 * 1024 * 1024;
const files = [];
let worker = null;
let draggedIndex = null;
let dropRow = null;
let nameSource = null;

function baseName(name) {
    return name.trim().replace(/\.pdf$/i, "").trim();
}

function clearDrop() {
    dropRow?.removeAttribute("data-pdf-drop");
    dropRow = null;
}

function showError(message = "") {
    error.textContent = message;
    error.hidden = !message;
}

function renderFiles() {
    list.replaceChildren();
    list.hidden = files.length === 0;
    input.disabled = worker !== null;
    outputName.disabled = worker !== null;
    downloadButton.disabled = worker !== null || files.length < 2;
    files.forEach((file, index) => {
        const row = template.content.firstElementChild.cloneNode(true);
        row.dataset.index = index;
        row.querySelector("[data-pdf-drag]").draggable = worker === null;
        const choice = row.querySelector("[data-pdf-name-source]");
        choice.checked = nameSource === file;
        choice.disabled = worker !== null;
        choice.setAttribute("aria-label", `Usar nombre de ${file.name}`);
        row.querySelector(".hyt-pdf-file-name").textContent = file.name;
        for (const button of row.querySelectorAll("button")) {
            const action = button.dataset.pdfAction;
            button.disabled = worker !== null ||
                (action === "up" && index === 0) ||
                (action === "down" && index === files.length - 1);
            button.setAttribute("aria-label", `${button.title} ${file.name}`);
        }
        list.append(row);
    });
}

function moveFile(from, to) {
    if (from === to) return;
    const [file] = files.splice(from, 1);
    files.splice(to, 0, file);
    renderFiles();
    status.textContent = `${file.name} quedó en la posición ${to + 1}.`;
}

input.addEventListener("change", () => {
    showError();
    let total = files.reduce((bytes, file) => bytes + file.size, 0);
    const rejected = [];
    for (const file of input.files) {
        if (!file.name.toLowerCase().endsWith(".pdf") || file.size === 0) {
            rejected.push(`«${file.name}» debe ser un PDF con contenido.`);
        } else if (total + file.size > maximumBytes) {
            rejected.push(`«${file.name}» supera el límite total de 50 MB.`);
        } else {
            files.push(file);
            total += file.size;
        }
    }
    input.value = "";
    if (rejected.length) showError(rejected.join(" "));
    status.textContent = files.length ? `Archivos seleccionados: ${files.length}.` : "";
    renderFiles();
});

list.addEventListener("change", (event) => {
    if (!event.target.matches("[data-pdf-name-source]") || worker) return;
    nameSource = files[Number(event.target.closest("li").dataset.index)];
    outputName.value = baseName(nameSource.name);
});

list.addEventListener("click", (event) => {
    const button = event.target.closest("[data-pdf-action]");
    if (!button || worker) return;

    const index = Number(button.closest("li").dataset.index);
    const action = button.dataset.pdfAction;
    if (action === "remove") {
        const [removed] = files.splice(index, 1);
        if (removed === nameSource) {
            if (outputName.value === baseName(removed.name)) outputName.value = "PDF-unificado";
            nameSource = null;
        }
        status.textContent = `Se quitó ${removed.name}.`;
        showError();
        renderFiles();
        const next = list.children[Math.min(index, files.length - 1)];
        (next?.querySelector('[data-pdf-action="remove"]') ?? input).focus();
        return;
    }

    const target = index + (action === "up" ? -1 : 1);
    moveFile(index, target);
    const row = list.children[target];
    (row.querySelector(`[data-pdf-action="${action}"]:enabled`) ?? row.querySelector("button:enabled")).focus();
});

list.addEventListener("dragstart", (event) => {
    const handle = event.target.closest("[data-pdf-drag]");
    if (!handle || !event.dataTransfer || worker) return;
    draggedIndex = Number(handle.closest("li").dataset.index);
    event.dataTransfer.setData("text/plain", "");
    event.dataTransfer.effectAllowed = "move";
});

list.addEventListener("dragover", (event) => {
    if (draggedIndex === null) return;
    clearDrop();
    const row = event.target.closest("li");
    if (!row || Number(row.dataset.index) === draggedIndex) return;
    event.preventDefault();
    event.dataTransfer.dropEffect = "move";
    const bounds = row.getBoundingClientRect();
    row.dataset.pdfDrop = event.clientY < bounds.top + bounds.height / 2 ? "before" : "after";
    dropRow = row;
});

list.addEventListener("dragleave", (event) => {
    if (!list.contains(event.relatedTarget)) clearDrop();
});

list.addEventListener("drop", (event) => {
    if (draggedIndex === null || !dropRow || worker) return;
    event.preventDefault();
    const insertionIndex = Number(dropRow.dataset.index) + (dropRow.dataset.pdfDrop === "after" ? 1 : 0);
    const target = insertionIndex > draggedIndex ? insertionIndex - 1 : insertionIndex;
    clearDrop();
    moveFile(draggedIndex, target);
    draggedIndex = null;
});

list.addEventListener("dragend", () => {
    clearDrop();
    draggedIndex = null;
});

function finish() {
    worker?.terminate();
    worker = null;
    renderFiles();
    downloadButton.focus();
}

downloadButton.addEventListener("click", async () => {
    if (files.length < 2 || worker) return;
    showError();
    const name = baseName(outputName.value).replace(/[<>:"/\\|?*\x00-\x1f]/g, "-").replace(/[. ]+$/, "");
    const downloadName = (name || "PDF-unificado") + ".pdf";
    downloadButton.disabled = true;
    try {
        const destination = await window.hytSaveFile.choosePdfDestination(downloadName);
        if (!destination) { finish(); return; }
        status.textContent = "Preparando el PDF…";
        worker = new Worker(utility.dataset.workerUrl);
        worker.addEventListener("error", () => {
            status.textContent = "";
            showError("No se pudo iniciar el procesamiento de los PDF.");
            finish();
        });
        worker.addEventListener("message", async ({ data }) => {
            if (data.progress) {
                status.textContent = `Procesando archivo ${data.progress} de ${files.length}…`;
                return;
            }
            if (data.error) {
                status.textContent = "";
                showError(data.error);
            } else {
                try {
                    await window.hytSaveFile.write(destination, new Blob([data.bytes], { type: "application/pdf" }));
                    status.textContent = destination.write ? "PDF unificado guardado." : "PDF unificado. Se inició la descarga.";
                } catch {
                    status.textContent = "";
                    showError("No se pudo guardar el PDF.");
                }
            }
            finish();
        });
        worker.postMessage(files);
        renderFiles();
    } catch {
        status.textContent = "";
        showError("No se pudo preparar o guardar el PDF.");
        finish();
    }
});

renderFiles();
