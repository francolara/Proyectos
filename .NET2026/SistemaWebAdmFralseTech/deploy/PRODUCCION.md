# AdmFralsetech · Puesta en producción (Contabo)

Firma: FRANCO LARA · 05/12/2026 · Modificado: 10/12/2026 (pasos del CDT gratuito y pendientes)

Este documento prepara el paso a producción. **Ningún archivo de esta carpeta está activo.** Cada paso que crea recursos en el VPS o maneja secretos se ejecuta a mano y se confirma antes.

## 1. Requisitos que gestiona el titular del RUC

| Requisito | Dónde | Resultado |
|---|---|---|
| Certificado digital tributario (CDT) | Entidad certificadora acreditada por INDECOPI, o el CDT gratuito de SUNAT Operaciones en Línea para emisores electrónicos | Archivo `.pfx` y su clave |
| Registro del certificado | SOL › Empresas › Comprobantes de pago › SEE - Del contribuyente › Registro de certificado digital | Certificado vinculado al RUC |
| Usuario SOL secundario | SOL › Administración de usuarios secundarios, con perfil de emisión electrónica (SEE - Del contribuyente) | Usuario y clave para `sendBill` y `sendSummary` |
| Alta como emisor SEE - Del contribuyente | SOL › Comprobantes de pago › SEE - Del contribuyente › Afiliación | Series F/B habilitadas |
| Cuenta de detracciones | Banco de la Nación | Número de cuenta para la leyenda SPOT |

El usuario y la clave SOL principal **no** se usan en el sistema.

### 1.1 Pendiente: obtener el CDT gratuito de SUNAT

El certificado con el que se probó (05/12/2026) es **autofirmado y solo vale para beta**. En producción SUNAT exige un certificado válido. La opción elegida es el **Certificado Digital Tributario (CDT) gratuito** de SUNAT, que sirve para el SEE - Del contribuyente.

1. Revisar los requisitos vigentes en https://cpe.sunat.gob.pe/certificado-digital-tributario. A la fecha: no tener un CDT vigente, no haber obtenido más de dos CDT y aceptar los términos y condiciones. Notas de prensa antiguas piden además RUC activo y renta de tercera categoría.
2. Entrar a SOL con la clave SOL del RUC, desde Google Chrome y en un equipo sin programas de congelamiento del sistema.
3. Ir a **Empresas › Comprobantes de Pago › Certificado Digital Tributario - CDT › Solicitar Certificado Digital Tributario**, aceptar los términos y descargar el certificado.
4. Guardar el certificado como `.pfx` (o `.p12`) con su clave en un lugar seguro, fuera de Git y fuera de la carpeta del proyecto.
5. Registrar el certificado en SOL (fila "Registro del certificado" de la tabla anterior).
6. Crear el usuario SOL secundario con perfil de emisión electrónica.
7. Probar el CDT real **todavía en BETA**: en desarrollo, apuntar `Sunat:CertificatePath` y `Sunat:CertificatePassword` (user-secrets) al `.pfx` real, emitir una factura de prueba y confirmar que queda aceptada.
8. Recién entonces seguir con la sección 5 (de beta a producción).

Datos a tener en cuenta: el CDT tiene una vigencia de 3 años (anotar la fecha de vencimiento para renovarlo) y SUNAT lo entrega en esta modalidad hasta el 31/12/2027. El titular lo puede cancelar desde SOL.

## 2. Secretos (fuera de Git)

| Clave de configuración | Origen | Dónde vive en producción |
|---|---|---|
| `ConnectionStrings__AdmFralsetech` | Login `admfralsetech_app` | `/srv/fralse/compose/admfralsetech.env` (chmod 600) |
| `Sunat__CertificatePassword` | Clave del `.pfx` | `admfralsetech.env` |
| `Sunat__SolUser`, `Sunat__SolPassword` | Usuario SOL secundario (solo el usuario, sin el RUC) | `admfralsetech.env` |
| Certificado `.pfx` | CDT | `/srv/fralse/secrets/admfralsetech/sunat-certificado.pfx`, montado como secreto de Compose en `/run/secrets/sunat-certificado.pfx` |
| `CloudflareTurnstile__*`, `CloudflareR2__*` | Panel de Cloudflare | `admfralsetech.env` |

En desarrollo los mismos valores van en user-secrets del proyecto Web (`dotnet user-secrets set "Sunat:CertificatePath" ...`). El certificado de prueba autofirmado vive en `%APPDATA%\AdmFralsetech\certs` y solo sirve para el ambiente beta.

## 3. Base de datos

1. Generar el paquete SQL en la PC de desarrollo (no ejecuta nada):

   ```powershell
   ..\..\Basededatos\DbAdmFralsetech\Desplegar-Local.ps1 -GenerarPaquete .\paquete-admfralsetech.sql
   ```

2. Copiarlo al VPS y ejecutarlo dentro de `fralse-sqlserver` con `sqlcmd -C -b -I -f 65001 -S localhost -U sa -P "$MSSQL_SA_PASSWORD" < paquete-admfralsetech.sql`.
3. Crear el login de la aplicación con una clave generada en el VPS y darle permisos mínimos sobre la base: `db_datareader`, `db_datawriter` y `GRANT EXECUTE`.
4. Crear el administrador inicial con `tools/AdmFralsetech.Admin`. Después, ejecutar `-ConfiguracionInicial` y completar **Configuración › Datos de la empresa**: RUC real, dirección, ubigeo, cuenta de detracciones y ambiente **BETA**.
5. Añadir `SistemaWebAdmFralsetech` al arreglo `DATABASES` de `/usr/local/sbin/fralse-sql-backup` siguiendo la sección 11.3 de `DOCUMENTACION_INFRAESTRUCTURA_FRALSE.md`. Así entra en el respaldo diario de las 03:00, que se cifra con age, se sube a R2 y conserva 7 copias. Probar una restauración.

## 4. Contenedor y proxy

1. Construir y publicar la imagen `ghcr.io/francolara/admfralsetech:<sha>` desde el `Dockerfile` de la raíz del proyecto, con un registro privado.
2. Copiar `compose.admfralsetech.yml` a `/srv/fralse/compose/`. Crear también `admfralsetech.compose.env` con `ADM_IMAGE`, `ADM_DOMAIN`, `ADM_TRUSTED_PROXY_IP`, `ADM_BACKEND_NETWORK`, `ADM_EGRESS_NETWORK`, `ADM_SUNAT_CERT_FILE` y `ADM_ENV_FILE`.
3. Validar: `docker compose --env-file admfralsetech.compose.env -f compose.admfralsetech.yml config -q`.
4. Hacer el primer arranque manual. Las siguientes versiones se publican con `fralse-deploy-admfralsetech.sh <sha>`, que tiene chequeo de salud y reversión.
5. Activar `nginx.admfralsetech.conf.example` con el dominio real y el certificado Origin CA, validar con `nginx -t` y configurar el DNS y Turnstile en Cloudflare.

## 5. De beta a producción SUNAT

1. Con ambiente **BETA**, emitir y enviar una factura, una boleta (resumen diario), una nota de crédito y una baja. Todas deben quedar aceptadas.
2. Cargar el CDT real y el usuario SOL secundario. Reiniciar el contenedor.
3. Cambiar el ambiente a **PRODUCCION** en Datos de la empresa.
4. En **Configuración › Correlativo de cotizaciones**, desactivar "Reinicio anual" (desde el 10/12/2026 el correlativo es continuo; el número toma el año nuevo pero el contador sigue).
5. Emitir el primer comprobante real con un monto bajo y verificarlo en *Consulta de validez del CPE* de SUNAT.
6. Revisar a diario la bandeja **Envíos a SUNAT** (el envío es manual: al emitir solo se numera y firma):
   - Facturas y notas F: plazo de 3 días calendario.
   - Resumen diario de boletas: a más tardar al día siguiente.
   - Bajas: dentro de los 7 días.

## 6. Verificado en beta (05/12/2026)

| Prueba | Resultado |
|---|---|
| Factura F001-1 con detracción 037 (12 %) y crédito en 1 cuota por el neto | Aceptada, con CDR |
| Boleta B001-1 por resumen diario RC-20261205-2 | Aceptada por ticket |
| Nota de crédito FC01-1 (anulación de la operación) | Aceptada, con CDR |
| Comunicación de baja RA-20261205-1 | Aceptada por ticket |

Corrección encontrada durante la prueba: las líneas del resumen diario deben llevar la tasa del IGV (`cbc:Percent`). SUNAT rechazaba el resumen con el error 2992.
