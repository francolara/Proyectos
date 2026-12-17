// Firma: FRANCO LARA | Create date: 13/12/2026 | Abre Guardar como con el nombre sugerido para los PDF que se unen en HYT.
// Firma: FRANCO LARA | Create date: 10/12/2026 | Abre directamente el selector de carpeta y conserva los archivos existentes con el mismo nombre. Sugiere el nombre del Excel en Guardar como.
(() => {
    const canChoose = typeof window.showDirectoryPicker === 'function';

    function allowBrowserDownload() {
        return window.confirm('Este navegador no ofrece el selector de HYT. Para elegir la carpeta, activa «Preguntar dónde guardar cada archivo» en los ajustes de descargas. ¿Quieres continuar con la configuración actual?');
    }

    async function chooseDirectory() {
        try {
            return await window.showDirectoryPicker({ mode: 'readwrite' });
        } catch (error) {
            if (error.name === 'AbortError') return null;
            throw error;
        }
    }

    async function chooseFile(name, options = {}) {
        try {
            return await window.showSaveFilePicker({
                ...options,
                suggestedName: name.replace(/[<>:"/\\|?*\x00-\x1f]/g, '-')
            });
        } catch (error) {
            if (error.name === 'AbortError') return null;
            throw error;
        }
    }

    async function choosePdfDestination(name) {
        if (typeof window.showSaveFilePicker !== 'function')
            return allowBrowserDownload() ? { name } : null;

        const file = await chooseFile(name, {
            types: [{ description: 'Documento PDF', accept: { 'application/pdf': ['.pdf'] } }],
            excludeAcceptAllOption: true
        });
        if (!file) return null;

        return {
            write: async blob => {
                const writable = await file.createWritable();
                await blob.stream().pipeTo(writable);
            }
        };
    }

    async function writeToDirectory(directory, name, stream) {
        const safeName = name.replace(/[<>:"/\\|?*\x00-\x1f]/g, '-').replace(/[. ]+$/, '') || 'documento';
        const dot = safeName.lastIndexOf('.');
        const base = dot > 0 ? safeName.slice(0, dot) : safeName;
        const extension = dot > 0 ? safeName.slice(dot) : '';

        // Serializa la elección del nombre y la escritura entre pestañas de HYT.
        await navigator.locks.request('hyt-save-file', async () => {
            let candidate = safeName;
            for (let suffix = 1; ; suffix++) {
                try {
                    await directory.getFileHandle(candidate);
                } catch (error) {
                    if (error.name === 'NotFoundError') break;
                    if (error.name !== 'TypeMismatchError') throw error;
                }
                candidate = base + ' (' + suffix + ')' + extension;
            }
            const handle = await directory.getFileHandle(candidate, { create: true });
            try {
                const writable = await handle.createWritable();
                await stream.pipeTo(writable);
            } catch (error) {
                await directory.removeEntry(candidate).catch(() => {});
                throw error;
            }
        });
    }

    async function choose(name) {
        if (!canChoose) return allowBrowserDownload() ? { name } : null;
        const directory = await chooseDirectory();
        return directory ? { write: blob => writeToDirectory(directory, name, blob.stream()) } : null;
    }

    async function write(destination, blob) {
        if (destination.write) return destination.write(blob);
        const url = URL.createObjectURL(blob);
        const link = document.createElement('a');
        link.href = url;
        link.download = destination.name;
        document.body.append(link);
        link.click();
        link.remove();
        setTimeout(() => URL.revokeObjectURL(url), 60_000);
    }

    window.hytSaveFile = { canChoose, allowBrowserDownload, chooseDirectory, chooseFile, choosePdfDestination, writeToDirectory, choose, write };
})();
