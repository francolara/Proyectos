// Firma: FRANCO LARA - 05/12/2026 | Metadatos de archivos privados (firma del documento) reutilizados de HYT.
namespace AdmFralsetech.Application.Followup;
public sealed record DocumentKind(string Key,string Code,string Title,string Permission);
public sealed record DocumentAttachment(string NombreOriginal,string ClaveAlmacenamiento,string TipoContenido,long TamanoBytes,string SHA256);
