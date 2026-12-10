# AdmFralsetech — Plan de trabajo

Sistema administrativo web para **FRALSE TECH S.A.C.**: clientes, comercial (cotizaciones), productos y servicios, y facturación electrónica emitida directamente a SUNAT.

- Firma: FRANCO LARA — 05/12/2026 (plan inicial consolidado; incluye la administración de usuarios, perfiles de acceso y auditoría como en HYT, el correlativo configurable de cotizaciones, el formato de cotización con encabezado estilo HYT y el formato moderno de factura, boleta y nota de crédito con logo; fases 0 a 6 implementadas y verificadas en local y en SUNAT beta; fase 7 preparada sin desplegar).
- Estado: **fases 0 a 6 terminadas** (05/12/2026); emisión validada en SUNAT beta. **Fase 7 preparada** (archivos en `deploy/`), pendiente de CDT real, usuario SOL secundario y despliegue confirmado.

---

## 1. Decisiones tomadas

| Tema | Decisión |
|---|---|
| Proyecto | Nuevo e independiente: `AdmFralsetech`, en `.NET2026/SistemaWebAdmFralseTech` |
| Arquitectura | La misma de HYT: .NET 10, MVC con Razor, **ADO.NET + procedimientos almacenados**, sin ORM |
| Código base | Se copia y adapta de HYT, sin compartir librerías, para que un cambio en un sistema no afecte al otro |
| Base de datos | `SistemaWebAdmFralsetech` en el contenedor SQL de Contabo, con su propio login de aplicación |
| Scripts SQL | `Basededatos/DbAdmFralsetech/` en la raíz del repo (`Tablas/`, `StoreProcedure/`, `Script/`), según `AGENTS.md` |
| SUNAT | **Emisión directa (SEE – Del Contribuyente)**, sin OSE ni PSE |
| Certificado | **Certificado Digital Tributario (CDT) gratuito de SUNAT** (vigencia de 3 años) |
| Comprobantes | Factura (01), **Boleta (03)**, Nota de crédito (07). La nota de débito queda para más adelante |
| Monedas | **PEN y USD**, con tipo de cambio |
| Catálogos SUNAT | Precargados en tablas. **Sin pantallas de mantenimiento** por ahora |
| Diseño | Paleta tomada del logo de FralseTech. Listados e impresiones con el mismo patrón que HYT |

---

## 2. Estructura de la solución

```
.NET2026/SistemaWebAdmFralseTech/
  AdmFralsetech.slnx
  AdmFralsetech.Domain/          códigos de negocio
  AdmFralsetech.Contracts/       PagedResult, SearchFilter, RecordTrace
  AdmFralsetech.Application/     interfaces, modelos, EntityDefinition, reglas (IGV, detracción, totales)
  AdmFralsetech.Infrastructure/  SqlConnectionFactory, Sql*Repository, Sunat/ (UBL, firma, SOAP, CDR)
  AdmFralsetech.Web/             controllers, vistas, seguridad, impresión, wwwroot (adm-*.css/js)
  tools/                         pruebas SQL y de navegador, como en HYT
  docs/marca/logo-fralsetech.webp
  .ui-craft/brief.md, tokens.md

Basededatos/DbAdmFralsetech/
  Tablas/           un archivo por tabla
  StoreProcedure/   un archivo por procedimiento (CREATE OR ALTER, TRY/CATCH, sin SELECT *)
  Script/           seed de catálogos, alter, insert y update consolidados
```

**Se reutiliza de HYT, adaptándolo:** seguridad (usuarios, perfiles, permisos, auditoría, cambio de clave obligatorio, captcha, cookie), layout, grilla, filtros, popups, selector de fechas, tema claro/oscuro, selector de ubigeo, `EntityDefinition` para mantenimientos, firma JPG/PNG en R2 (`BudgetSignature`), renderizado de impresiones, despliegue con Docker, Nginx y Contabo.

---

## 3. Módulos

### 3.1 Clientes
Tipo de documento (catálogo 06: RUC, DNI, CE, sin documento), número, razón social o nombres y apellidos, nombre comercial, dirección fiscal, ubigeo, correo para comprobantes, condición de pago por defecto (contado o crédito a N días), agente de retención (Sí/No), activo.
Más adelante: autocompletar desde el padrón de SUNAT.

### 3.2 Contactos por cliente
Nombre, cargo, correo, teléfono, principal (Sí/No), recibe cotizaciones, recibe comprobantes, activo.

### 3.3 Productos y servicios
| Campo | Detalle |
|---|---|
| Código | Automático o manual |
| Tipo | Producto (bien) o Servicio |
| Descripción y descripción larga | La larga se usa en cotizaciones |
| Unidad de medida | Catálogo 03 (ZZ, NIU, HUR, MON…) |
| Afectación del IGV | Catálogo 07 (por defecto: 10, gravado) |
| Precio referencial | Monto, moneda (PEN/USD) e indicador de si incluye IGV |
| Modalidad por defecto | Precio fijo, por hora o mensual |
| Afecto a detracción | Sí/No. Si es Sí, se elige un código del maestro de detracciones |
| Activo | Sí/No |

### 3.4 Comercial: cotizaciones
- **Correlativo configurable** (como el número de presupuesto de HYT):
  - En *Configuración → Cotización* se define el prefijo (`COT`), si el número incluye el año (`COT-2026-0001`) y si se reinicia cada año.
  - Se indica **el número desde el que deben empezar** las cotizaciones. Después solo se puede mover a un número **mayor** que el último usado, con un motivo obligatorio y registro en auditoría.
  - El número se asigna al guardar, dentro de una transacción con bloqueo, para que dos usuarios nunca obtengan el mismo. Las versiones conservan el número (`COT-2026-0001 v2`).
- Formato moderno para servicios informáticos (ver la sección 7.4):
  - Número, versión, fecha, validez, cliente y contacto.
  - Secciones: resumen u objetivo, alcance, entregables, cronograma por fases o hitos, supuestos y exclusiones, garantía y soporte, consideraciones.
  - Ítems tomados de Productos y servicios, con descripción y precio editables. Modalidades: precio fijo, por hora, mensual recurrente y opcionales.
  - Condiciones de pago por hitos (por ejemplo 50 / 30 / 20 %), moneda PEN o USD, precios con o sin IGV.
- Estados: Borrador → Enviada → Aceptada / Rechazada / Vencida → Facturada. Versiones v1, v2…
- PDF con firmante, cargo y firma predeterminados (configurables).
- **Conversión a comprobante**, total o por hito.

### 3.5 Facturación
- Factura, boleta y nota de crédito en PEN o USD. La NC hereda la moneda y el tipo de cambio del comprobante que modifica.
- Serie y correlativo automáticos por tipo.
- Forma de pago: contado, o crédito con cuotas (obligatorio).
- Montos en letras según la moneda.
- Boleta: por encima de S/ 700 se exige identificar al comprador con DNI o CE.
- **Detracción:**
  - Si algún ítem está afecto y el total en soles supera el mínimo, el comprobante pasa a tipo de operación **1001** y lleva la leyenda **2006**, el código y porcentaje, el monto **en soles** (redondeado a enteros) y la cuenta del Banco de la Nación.
  - Si los ítems tienen distintos códigos, se aplica el de mayor porcentaje y queda un aviso para revisarlo.
- Salidas: PDF (representación impresa con logo, QR y hash), XML firmado y CDR descargables.

### 3.6 Configuración (una pantalla con pestañas)
- **Empresa:** RUC, razón social, nombre comercial, dirección fiscal, ubigeo, código de establecimiento (`0000`), teléfono, correo, logo.
- **Cotización:** subtítulo del encabezado (servicios, teléfono, correo y web), consideraciones predeterminadas, validez por defecto en días, firmante, cargo y firma adjunta (igual que en HYT). **Correlativo:** prefijo, si incluye el año, si se reinicia cada año, número inicial o siguiente, y el historial de cambios con su motivo.
- **Tributario:** porcentaje de IGV con vigencia, series (`F001`, `B001`, `FC01`, `BC01`), tipos de documento, cuenta de detracciones del Banco de la Nación, plazos de envío como parámetros.
- **SUNAT:** ambiente (beta o producción), estado del certificado (fecha de vencimiento) y si la credencial SOL está configurada. **Nunca se muestran secretos.**

### 3.7 Administración: usuarios, perfiles de acceso y auditoría (igual que en HYT)
Referencia: `.NET2026/SistemaWebHYT/PLAN_USUARIOS_PERMISOS_AUDITORIA_HYT.md` y sus pantallas `Users`, `Profiles`, `Audit` y `Account`.

**Menú Administración** → *Usuarios y permisos* (pestañas **Usuarios** y **Perfiles de acceso**) y *Auditoría*. Sin autorregistro: el administrador da de alta a cada usuario.

**Usuarios**
- Listado: nombres y apellidos, correo, perfil, activo/inactivo, situación del acceso (Disponible, Bloqueado por intentos, Pendiente de cambiar contraseña), último ingreso y acciones.
- Nuevo usuario: nombres, apellidos, correo (único, se usa para iniciar sesión), perfil, **contraseña temporal** (se genera, se puede copiar y solo se muestra una vez) y activo.
- Acciones según permiso: ver, editar datos o perfil, activar/desactivar, restablecer contraseña, desbloquear acceso, cerrar sesiones. No se eliminan físicamente los usuarios que tienen historial.
- Protecciones: nadie puede ver la contraseña de otro; desactivar, restablecer o cerrar sesiones invalida los accesos anteriores; no se puede desactivar ni quitar privilegios al último administrador activo.

**Perfiles de acceso**
- Un perfil por usuario. Se pueden crear, editar y duplicar perfiles, y ver cuántos usuarios usa cada uno.
- **Matriz de permisos:** una fila por módulo con casillas de acciones en lenguaje claro (Consultar, Crear, Editar, Activar/Desactivar, Cambiar estado, Imprimir, Descargar) y acciones especiales identificables (Emitir a SUNAT, Anular comprobante, Restablecer contraseña). Incluye marcar todo el módulo, copiar un perfil y un resumen antes de guardar.
- Los permisos se validan en el servidor y en SQL. Ocultar un botón no reemplaza esa validación.
- Perfiles iniciales (ajustables):

| Perfil | Uso |
|---|---|
| Administrador | Todo, incluidos usuarios, perfiles, configuración y auditoría |
| Comercial | Clientes, contactos, productos y servicios, cotizaciones |
| Facturación | Comprobantes, emisión a SUNAT, notas de crédito, tipo de cambio |
| Consulta | Solo lectura e impresión autorizada |

- Códigos de permiso (internos, no se muestran al administrador): `CLIENTES.*`, `CONTACTOS.*`, `PRODUCTOS.*`, `COTIZACIONES.*`, `COMPROBANTES.*` (con `EMITIR` y `ANULAR`), `TIPO_CAMBIO.*`, `CONFIGURACION.*`, `USUARIOS.*`, `AUDITORIA.CONSULTAR`.

**Mi cuenta**
- Primer ingreso con la contraseña temporal: el usuario queda restringido a cambiarla (las URL directas y las descargas se bloquean), y al cambiarla se invalidan las sesiones anteriores.
- *Cambiar contraseña* siempre disponible en la cabecera (pide la actual, la nueva y la confirmación), con el botón de mostrar u ocultar como en HYT.
- Se mantienen el captcha (Turnstile), el bloqueo por intentos, la sesión de 30 minutos y la recarga de permisos.

**Auditoría**
- Pantalla de solo consulta. Filtros: rango de fechas (por defecto el último mes), usuario, módulo, acción, registro y texto. Paginación SQL de 20.
- Detalle en un popup con responsable, fecha, motivo y una tabla Campo / Antes / Después con nombres de negocio (sin JSON).
- Eventos: usuarios, perfiles y permisos, contraseñas, bloqueos, ingresos, cambios en maestros, estados de cotización, emisión, anulación y respuestas de SUNAT.
- Nunca se registran contraseñas, hashes, tokens, el `.pfx` ni la clave SOL. La auditoría es inmutable.

**Base de datos:** `AspNetUsers` (con apellidos, obligación de cambiar la contraseña, fecha de cambio, último ingreso), `AspNetRoles`, `AspNetUserRoles`, `Permiso`, `RolPermiso`, `EventoAuditoria`. El hash se genera en C#; SQL nunca recibe contraseñas en texto claro.

---

## 4. Integración con SUNAT (emisión directa)

### 4.1 Trámites del contribuyente (en SOL, en paralelo con el desarrollo)
1. Solicitar el **CDT**: *Empresas → Comprobantes de pago → Certificado Digital Tributario*. Descargar el `.pfx` y guardar su contraseña.
   Condiciones: no tener otro CDT vigente y no haber obtenido más de dos. Confirmar al tramitar si piden RUC activo y renta de tercera categoría.
2. Afiliarse como emisor electrónico en **SEE – Del Contribuyente**.
3. Registrar el certificado en SOL.
4. Crear un **usuario SOL secundario** con permisos solo de envío de comprobantes. **Nunca se usa la Clave SOL principal.**

### 4.2 Flujos técnicos
| Comprobante | Envío | Respuesta |
|---|---|---|
| Factura y su NC | `sendBill`, individual (ZIP con XML firmado) | CDR inmediato |
| Boleta y su NC | **Resumen diario** con `sendSummary` | Ticket, luego `getStatus` hasta tener el CDR |
| Anular una factura | **Comunicación de baja** (`sendSummary`) | Ticket, luego `getStatus` |
| Anular una boleta | Resumen diario con estado "anulado" | Ticket, luego `getStatus` |

Pasos del motor de emisión: generar el UBL 2.1 desde la base, firmarlo con `SignedXml` y el `.pfx`, armar el ZIP `RUC-TT-SERIE-NUMERO.zip`, enviarlo por SOAP con WS-Security (`RUC+USUARIO` y clave), leer el CDR y actualizar el estado (Aceptado / Observado / Rechazado). Se reintenta ante fallos de comunicación y se avisa de los comprobantes pendientes dentro del plazo.

**Ambientes:** primero **beta** (credenciales de prueba, sin esperar los trámites) y luego producción.

### 4.3 Secretos
El `.pfx`, su contraseña y el usuario y clave SOL secundarios se guardan **fuera de la base**, en secretos del servidor como la cadena de conexión de HYT (o cifrados con DataProtection). Nunca se escriben en logs ni en pantallas.

---

## 5. Catálogos SUNAT precargados (sin mantenimiento)

| Tabla | Catálogo | Ejemplos |
|---|---|---|
| CatSunatTipoComprobante | 01 | 01 Factura, 03 Boleta, 07 NC, 08 ND |
| CatSunatMoneda | 02 | PEN, USD |
| CatSunatUnidadMedida | 03 | ZZ, NIU, HUR, MON |
| CatSunatTributo | 05 | 1000 IGV, 9997 Exonerado, 9998 Inafecto |
| CatSunatTipoDocIdentidad | 06 | 6 RUC, 1 DNI, 4 CE, 0 sin documento |
| CatSunatAfectacionIGV | 07 | 10 Gravado, 20 Exonerado, 30 Inafecto |
| CatSunatMotivoNC | 09 | 01 Anulación, 07 Devolución por ítem, 13 Ajuste de montos/fechas |
| CatSunatMotivoND | 10 | Para el futuro |
| CatSunatTipoPrecio | 16 | 01 Precio unitario con IGV |
| CatSunatTipoOperacion | 51 | 0101 Venta interna, 1001 Sujeta a detracción |
| CatSunatLeyenda | 52 | 1000 Monto en letras, 2006 Detracción |
| **CatSunatDetraccion** | 54 | 037 Demás servicios gravados con IGV, 12 %, mínimo S/ 700 (código, descripción, %, mínimo, vigencia) |
| CatSunatMedioPago | 59 | Medios de pago de la detracción |
| Ubigeo | INEI | Se reutiliza el de HYT |

> Confirmar con el contador la tasa de detracción vigente para los servicios de FralseTech.

---

## 6. Modelo de datos (tablas principales)

- **Configuración:** `Empresa`, `ConfiguracionCotizacion`, `CotizacionCorrelativo` (prefijo, año, siguiente número) y `CotizacionCorrelativoHistorial` (cambios con su motivo), `FirmaDocumento`, `TasaIGV`, `SerieComprobante`, `TipoDocumento`, `ParametroSistema`, `TipoCambio` (fecha, compra, venta).
- **Maestros:** `Cliente`, `ContactoCliente`, `ProductoServicio`.
- **Comercial:** `Cotizacion`, `CotizacionVersion`, `CotizacionItem`, `CotizacionHito`, `CotizacionSeccion`.
- **Facturación:** `Comprobante`, `ComprobanteItem`, `ComprobanteCuota`, `ComprobanteReferencia` (NC → factura o boleta), `ComprobanteCotizacion`.
- **SUNAT:** `EnvioSunat` (XML, ZIP, CDR, ticket, estado, intentos), `ResumenDiario`, `ResumenDiarioDetalle`, `ComunicacionBaja`, `ComunicacionBajaDetalle`.
- **Catálogos:** las tablas `CatSunat*` y `Ubigeo`.
- **Seguridad:** `AspNetUsers`, `AspNetRoles`, `AspNetUserRoles`, `Permiso`, `RolPermiso`, `EventoAuditoria`.

---

## 7. Diseño e identidad visual

Logo de referencia: `docs/marca/logo-fralsetech.webp`.

### 7.1 Paleta tomada del logo
Valores aproximados medidos a ojo sobre la imagen; confirmarlos con el archivo vectorial original.

| Token | Color | Uso |
|---|---|---|
| `--adm-brand` | `#448EF7` | Azul de la "F": botones primarios, acento lateral de selección, iconos |
| `--adm-brand-hover` | `#2F74DB` | Hover y estado activo |
| `--adm-brand-text` | `#1F5FC4` | Enlaces y texto azul sobre blanco (contraste ≥ 4.5:1) |
| `--adm-steel` | `#DDE9F4` | Gris acero de la "T" y "TECH": cabecera de tabla, fondos suaves, chips |
| `--adm-cyan` | `#BDE6F7` | Líneas de "S.A.C.": divisores, hover de fila, filetes de impresión |
| `--adm-ink` | `#0F1B2D` | Azul noche (complementario): menú lateral, banda de impresión, títulos |
| `--adm-bg` | `#F5F8FC` | Fondo de la aplicación |
| `--adm-border` | `#DCE3EC` | Bordes |
| `--adm-muted` | `#5B6676` | Texto secundario |

Las escalas de espaciado, radios, tipografía (Segoe UI / Arial) y modo claro/oscuro siguen las de HYT; solo cambia la identidad de color (rojo → azul FralseTech).

⚠️ **El logo está pensado para fondo oscuro:** las letras "FRALSE" son blancas y desaparecen sobre papel blanco. Por eso:
- En la aplicación, el logo va sobre el menú o la cabecera en `--adm-ink`.
- En las impresiones (fondo blanco) el logo va dentro de un **recuadro `--adm-ink`** (como el bloque rojo de HYT), o se usa una **versión del logo para fondo claro** ("FRALSE" en `--adm-ink`). Conviene conseguir esa variante.

### 7.2 Listados (igual que en HYT)
Tabla dominante al ancho disponible, filtros arriba, popups con barra de título de color de marca, KPI de estados, paginación, acciones como botones con texto, acento lateral azul en la fila seleccionada, adaptación a celular (menú plegable, grilla con desplazamiento, controles de 44 px).

### 7.3 Impresión de listados (igual que en HYT)
Fondo blanco, orientación horizontal, logo y filtros aplicados en la cabecera, **todas las filas sin truncar**, fecha y usuario de impresión.

### 7.4 Impresión de cotización (A4 vertical)

**Encabezado (aprobado por el usuario, tomado del modelo de HYT):** se repite en todas las páginas.

```
┌──────────┐
│  LOGO    │        FRALSE TECH S.A.C.          ← razón social, grande y en negrita, centrada
│ (recuadro│        RUC 20XXXXXXXXX              ← en negrita, centrado
│  oscuro) │
└──────────┘
──────────────────────────────────────────────────────────────  ← filete fino
 DESARROLLO DE SOFTWARE, … / Teléfono … E-mail … Web …         ← subtítulo pequeño, en mayúsculas, centrado
```
- La razón social, el RUC y el subtítulo vienen de **Configuración** (Empresa y Cotización).
- El logo va en un **recuadro azul noche `--adm-ink`**, igual que el bloque rojo del logo de HYT. Así se leen las letras blancas "FRALSE" sobre el papel blanco. Si más adelante se consigue una versión del logo para fondo claro, se usa sin recuadro.
- El filete usa `--adm-ink` o `--adm-brand`, y el resto de la hoja es blanco.

**Cuerpo moderno y profesional:**
1. **Franja del documento:** "COTIZACIÓN" + número y versión (`COT-2026-0001 · v1`) a la izquierda; fecha de emisión, validez ("Válida hasta 20/12/2026") y moneda a la derecha, en pequeños bloques etiqueta–valor.
2. **Cliente y contacto**, en dos tarjetas con borde fino `--adm-border`:
   - *Cliente:* razón social o nombre, RUC o DNI, dirección.
   - *Atención:* nombre del contacto, cargo, correo y teléfono.
3. **Asunto o resumen:** una línea en negrita con el nombre del proyecto o servicio y, si se quiere, un párrafo breve con el objetivo.
4. **Detalle de la cotización:** tabla con cabecera `--adm-steel` y filas separadas por líneas finas `--adm-cyan`:
   `N.° | Descripción (título en negrita + descripción larga en gris) | Modalidad | Cant. | Unidad | P. unitario | Importe`.
   Agrupable por fase o sección. Los ítems opcionales van aparte, rotulados "Opcional", y no suman al total.
5. **Totales**, en un bloque alineado a la derecha: Subtotal (valor de venta), IGV (con el porcentaje de Configuración) y **Total** destacado en `--adm-brand-text`. Debajo, el monto en letras y, si corresponde, la nota "Sujeto a detracción (12 %)".
6. **Condiciones comerciales:** forma de pago o hitos (por ejemplo 50 % a la aceptación, 30 % a la entrega y 20 % a la conformidad), plazo de entrega o cronograma, validez de la oferta.
7. **Consideraciones:** tomadas de Configuración y editables en cada cotización (alcance, supuestos y exclusiones, garantía y soporte), en una lista numerada.
8. **Firma:** imagen de la firma, nombre del firmante y cargo (de Configuración), alineados a la derecha.
9. **Pie de página:** "Página X de Y", número de cotización y, opcionalmente, correo y web.

Reglas de impresión: tipografía del sistema (Segoe UI/Arial), los números con alineación tabular a la derecha, ninguna fila se corta entre páginas, y la tabla repite su cabecera al pasar de página. La salida es PDF desde la misma vista (como `BudgetPrintRenderer` en HYT).

### 7.5 Impresión de comprobante: factura, boleta y nota de crédito (A4 vertical)

**Requisito del usuario:** formato **moderno**, con el **logo de FralseTech**, de la misma familia visual que la cotización. Nada de plantillas genéricas de facturador.

```
┌──────────┐                                        ╭────────────────────────╮
│  LOGO    │  FRALSE TECH S.A.C.                    │   RUC 20XXXXXXXXX      │
│ (recuadro│  Dirección fiscal · Distrito – Prov.   │ ────────────────────── │
│  oscuro) │  Teléfono · Correo · Web               │   FACTURA ELECTRÓNICA  │  ← franja --adm-ink, texto blanco
└──────────┘                                        │       F001-00000123    │
                                                    ╰────────────────────────╯
───────────────────────────────────────────────────────────────────────────  ← filete --adm-brand
```

1. **Encabezado:**
   - A la izquierda, el logo en su recuadro `--adm-ink` (el mismo de la cotización), con la razón social en negrita y debajo la dirección fiscal, el teléfono, el correo y la web, en texto pequeño gris.
   - A la derecha, una tarjeta con esquinas redondeadas y borde `--adm-brand`: arriba el RUC; en el centro, una franja `--adm-ink` con el tipo de comprobante en blanco ("FACTURA ELECTRÓNICA", "BOLETA DE VENTA ELECTRÓNICA" o "NOTA DE CRÉDITO ELECTRÓNICA"); abajo la serie y el número, grandes.
2. **Datos generales**, en una fila de bloques etiqueta–valor (etiqueta pequeña en mayúsculas grises, valor en negrita): fecha de emisión, fecha de vencimiento, moneda, forma de pago (Contado o Crédito), orden de compra o cotización de referencia.
3. **Cliente**, en una tarjeta de borde fino: razón social o nombre, RUC, DNI o CE, y dirección. Si corresponde, "Atención: contacto".
4. **Solo en la nota de crédito**, un bloque destacado `--adm-steel`: el comprobante que modifica (tipo, serie-número y fecha), el motivo (catálogo 09) y el sustento.
5. **Detalle**: tabla con cabecera `--adm-steel` y líneas finas `--adm-cyan`:
   `N.° | Código | Descripción (título en negrita + detalle en gris) | Unidad | Cant. | V. unitario | P. unitario | Importe`.
   Los números van alineados a la derecha con dígitos tabulares.
6. **Pie del detalle, en dos columnas:**
   - *Izquierda:* el monto en letras ("SON: MIL CIENTO OCHO CON 00/100 SOLES"). Si hay crédito, una tabla de cuotas (N.°, vencimiento, monto). Si hay detracción, un recuadro de aviso con borde `--adm-brand`: "Operación sujeta al SPOT – D. Leg. 940", código y porcentaje, monto en soles y cuenta del Banco de la Nación. En las facturas en USD, también el tipo de cambio usado.
   - *Derecha:* el bloque de totales: Op. gravadas, Op. exoneradas e inafectas (solo si las hay), Descuentos (si los hay), IGV con su porcentaje, y el **Importe total** destacado en una franja `--adm-ink` con texto blanco. En USD el símbolo es `US$`.
7. **Pie legal:**
   - **QR** a la izquierda, con el contenido que exige SUNAT (RUC | tipo | serie | número | IGV | total | fecha | tipo de documento del cliente | número de documento del cliente | hash).
   - Al lado: el hash (resumen de la firma), el texto "Representación impresa de la Factura Electrónica" (o del comprobante que corresponda), la consulta de validez en el portal de SUNAT y el **estado SUNAT** (Aceptado, Observado o Pendiente).
   - Una línea final con "Página X de Y", y la web y el correo de FralseTech.
8. **Marcas de agua:** "BORRADOR" mientras no se envíe a SUNAT, y "ANULADO" si el comprobante fue dado de baja.

Reglas:
- Fondo blanco, tipografía del sistema, colores de la paleta (ver la sección 7.1).
- Ninguna fila se corta entre páginas; la tabla repite su cabecera en cada página.
- La misma vista sirve para la pantalla, la descarga en PDF y el adjunto al enviar por correo.
- Están todos los datos obligatorios para la representación impresa; el diseño solo cambia la presentación, no los datos exigidos.
- Más adelante, si se pide, se puede agregar una versión en ticket de 80 mm para las boletas.

---

## 8. Fases

| Fase | Contenido | Resultado |
|---|---|---|
| **0. Base y administración** | Solución de 5 capas, base de datos, layout y tema FralseTech, login; **usuarios, perfiles de acceso con matriz de permisos, Mi cuenta y auditoría** adaptados de HYT; perfiles iniciales | Sistema con acceso y administración de usuarios |
| **1. Configuración y catálogos** | Pantalla de configuración; seed de catálogos SUNAT, detracciones y ubigeo; tipo de cambio | Empresa y parámetros listos |
| **2. Clientes y contactos** | Mantenimiento, listado e impresión | Maestro de clientes |
| **3. Productos y servicios** | Mantenimiento con tipo, IGV, precios y detracción | Catálogo de venta |
| **4. Comercial** | Cotizaciones, versiones, estados, PDF y conversión a comprobante | Cotizaciones listas para enviar |
| **5. Facturación interna** | Factura, boleta y NC en PEN/USD; IGV, detracción, cuotas, PDF con QR, XML UBL 2.1 | Comprobantes completos sin enviar |
| **6. SUNAT beta** | Firma, `sendBill`, resumen diario, comunicación de baja, tickets, CDR, reintentos, pendientes | Emisión validada en beta |
| **7. Producción** | CDT real, usuario SOL secundario, despliegue en Contabo, backups | En producción |

---

### Avance al 05/12/2026
- **Fases 0, 1 y 2: terminadas y verificadas en local.** Base `SistemaWebAdmFralsetech` en `.\SQLEXPRESS`, desplegada con `Basededatos/DbAdmFralsetech/Desplegar-Local.ps1` (y `-ConfiguracionInicial` para el script 006).
- Administrador inicial `luifranco20@gmail.com` (perfil Administrador), creado con `tools/AdmFralsetech.Admin` (`crear-admin`). La contraseña vigente está solo en `admin.credenciales-local.txt`, excluido de git.
- Verificado en el navegador:
  - Ingreso y cambio obligatorio de contraseña.
  - Configuración (empresa, ubigeo, firmante), correlativo de cotizaciones (`COT-2026-0120`), series (rechaza `B` en factura) y firma.
  - Clientes: validación de RUC, crédito y ubigeo; RUC duplicado.
  - Contactos: buscador de clientes; correo obligatorio si recibe documentos.
  - Tipo de cambio: compra ≤ venta.
  - Listado impreso, usuarios, perfiles y auditoría.
- Desarrollo local sin Cloudflare: ejecutar con `--CloudflareTurnstile:Enabled=false` (solo surte efecto en Development).
- **Fases 3 y 4:** productos y servicios con detracción. Cotizaciones con versiones y estados (enviada, aceptada, rechazada, vencida, facturada), impresión A4 y botón «Generar comprobante». Verificado con COT-2026-0120.
- **Fase 5:** factura, boleta y nota de crédito en PEN/USD.
  - Cálculo SUNAT por línea, detracción (mayor tasa de los ítems, sobre S/ 700, monto entero en soles), cuotas por el neto pendiente.
  - Numeración al emitir, representación impresa A4 con QR y hash, XML UBL 2.1.
  - Tablas: `Comprobante`, `ComprobanteItem`, `ComprobanteCuota`, `EnvioSunat`, `ResumenSunat`, `ResumenSunatDetalle`.
  - `Comprobante.Estado` ampliado a NVARCHAR(16) por `BAJA_PENDIENTE`.
- **Fase 6, bandeja Envíos a SUNAT** (`Facturacion/Sunat`):
  - Firma XAdES (SHA-256), `sendBill`, resumen diario (RC), comunicación de baja (RA), `getStatus` por ticket, CDR y reintento masivo.
  - Probado en beta con RUC de prueba `20000000001`, certificado autofirmado y usuario `MODDATOS`. Aceptados: F001-1 (detracción 037 y crédito), boleta B001-1 por RC-20261205-2, FC01-1 y la baja RA-20261205-1.
  - Corrección: las líneas del RC deben llevar `cbc:Percent` (error 2992).
- **Fase 7, preparada sin desplegar** (guía en `deploy/PRODUCCION.md`):
  - `Dockerfile`, `deploy/compose.admfralsetech.yml` con el certificado como secreto de Compose, `admfralsetech.env.example`, `nginx.admfralsetech.conf.example` y `fralse-deploy-admfralsetech.sh` con reversión.
  - `Desplegar-Local.ps1 -GenerarPaquete` arma un solo script SQL para ejecutar en el contenedor.
  - Respaldo: añadir la base al `fralse-sql-backup` existente.
- Datos locales de prueba: el RUC de la empresa está en `20000000001` (prueba beta) y la cuenta de detracciones es ficticia. Reemplazarlos por los reales antes de producción.
- Secretos locales: `Sunat:CertificatePath` y `Sunat:CertificatePassword` en user-secrets del proyecto Web; el certificado de prueba está en `%APPDATA%\AdmFralsetech\certs`.

## 9. Pendientes y riesgos
- ~~Conseguir la variante del logo para fondo claro~~: hecha el 10/12/2026 (`wwwroot/images/logo-fralsetech-claro.webp`). Falta el archivo vectorial original si se quiere más nitidez.
- Confirmar con el contador la tasa de detracción y si FralseTech es agente de retención o buen contribuyente.
- Tramitar el CDT gratuito de SUNAT y el usuario SOL secundario: pasos en `deploy/PRODUCCION.md` §1.1. El certificado actual es autofirmado y solo sirve para beta.
- Verificar los plazos vigentes de envío del resumen diario y de la comunicación de baja; se guardan como parámetros.

### Fuentes
- https://cpe.sunat.gob.pe/certificado-digital-tributario
- https://cpe.sunat.gob.pe/uso-de-certificado-digital-en-la-emision-electronica
- https://cpe.sunat.gob.pe/noticias/comprobantes-desde-los-sistemas-del-contribuyente
