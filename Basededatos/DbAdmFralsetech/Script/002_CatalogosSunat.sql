-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Carga catálogos SUNAT (01, 02, 03, 05, 06, 07, 09, 10, 16, 51, 52, 54, 59). Idempotente.
-- =============================================
SET NOCOUNT ON;
SET XACT_ABORT ON;
BEGIN TRANSACTION;

MERGE dbo.Moneda AS destino
USING (VALUES (N'PEN', N'Soles', N'S/', N'SOLES'), (N'USD', N'Dólares americanos', N'US$', N'DÓLARES AMERICANOS'))
    AS origen (Codigo, Nombre, Simbolo, NombreLetras)
ON destino.Codigo = origen.Codigo
WHEN MATCHED THEN UPDATE SET Nombre = origen.Nombre, Simbolo = origen.Simbolo, NombreLetras = origen.NombreLetras
WHEN NOT MATCHED THEN INSERT (Codigo, Nombre, Simbolo, NombreLetras) VALUES (origen.Codigo, origen.Nombre, origen.Simbolo, origen.NombreLetras);

MERGE dbo.CatSunatTipoComprobante AS destino
USING (VALUES ('01', N'Factura'), ('03', N'Boleta de venta'), ('07', N'Nota de crédito'), ('08', N'Nota de débito'),
    ('09', N'Guía de remisión remitente'), ('20', N'Comprobante de retención'), ('40', N'Comprobante de percepción'))
    AS origen (Codigo, Descripcion)
ON destino.Codigo = origen.Codigo
WHEN MATCHED THEN UPDATE SET Descripcion = origen.Descripcion
WHEN NOT MATCHED THEN INSERT (Codigo, Descripcion) VALUES (origen.Codigo, origen.Descripcion);

MERGE dbo.CatSunatTipoDocIdentidad AS destino
USING (VALUES (N'6', N'Registro Único de Contribuyentes', N'RUC', 1), (N'1', N'Documento Nacional de Identidad', N'DNI', 2),
    (N'4', N'Carné de extranjería', N'CE', 3), (N'7', N'Pasaporte', N'PAS', 4), (N'A', N'Cédula diplomática de identidad', N'CDI', 5),
    (N'B', N'Documento de identidad del país de residencia (no domiciliado)', N'DOC', 6),
    (N'0', N'Sin documento (no domiciliado / sin RUC)', N'S/D', 7))
    AS origen (Codigo, Descripcion, Abreviatura, Orden)
ON destino.Codigo = origen.Codigo
WHEN MATCHED THEN UPDATE SET Descripcion = origen.Descripcion, Abreviatura = origen.Abreviatura, Orden = origen.Orden
WHEN NOT MATCHED THEN INSERT (Codigo, Descripcion, Abreviatura, Orden) VALUES (origen.Codigo, origen.Descripcion, origen.Abreviatura, origen.Orden);

MERGE dbo.CatSunatUnidadMedida AS destino
USING (VALUES (N'ZZ', N'Unidad (servicios)'), (N'NIU', N'Unidad (bienes)'), (N'HUR', N'Hora'), (N'MIN', N'Minuto'),
    (N'DAY', N'Día'), (N'WEE', N'Semana'), (N'MON', N'Mes'), (N'ANN', N'Año'), (N'C62', N'Pieza'), (N'SET', N'Juego / conjunto'),
    (N'BX', N'Caja'), (N'PK', N'Paquete'), (N'KGM', N'Kilogramo'), (N'MTR', N'Metro'), (N'LTR', N'Litro'), (N'GB', N'Gigabyte'), (N'TB', N'Terabyte'))
    AS origen (Codigo, Descripcion)
ON destino.Codigo = origen.Codigo
WHEN MATCHED THEN UPDATE SET Descripcion = origen.Descripcion
WHEN NOT MATCHED THEN INSERT (Codigo, Descripcion) VALUES (origen.Codigo, origen.Descripcion);

MERGE dbo.CatSunatTributo AS destino
USING (VALUES ('1000', N'IGV', 'VAT', N'Impuesto General a las Ventas'), ('1016', N'IVAP', 'VAT', N'Impuesto a la Venta de Arroz Pilado'),
    ('2000', N'ISC', 'EXC', N'Impuesto Selectivo al Consumo'), ('7152', N'ICBPER', 'OTH', N'Impuesto a la bolsa plástica'),
    ('9995', N'EXP', 'FRE', N'Exportación'), ('9996', N'GRA', 'FRE', N'Gratuito'), ('9997', N'EXO', 'VAT', N'Exonerado'),
    ('9998', N'INA', 'FRE', N'Inafecto'), ('9999', N'OTROS', 'OTH', N'Otros tributos'))
    AS origen (Codigo, Nombre, CodigoInternacional, Descripcion)
ON destino.Codigo = origen.Codigo
WHEN MATCHED THEN UPDATE SET Nombre = origen.Nombre, CodigoInternacional = origen.CodigoInternacional, Descripcion = origen.Descripcion
WHEN NOT MATCHED THEN INSERT (Codigo, Nombre, CodigoInternacional, Descripcion) VALUES (origen.Codigo, origen.Nombre, origen.CodigoInternacional, origen.Descripcion);

MERGE dbo.CatSunatAfectacionIGV AS destino
USING (VALUES ('10', N'Gravado - Operación onerosa', '1000', 1), ('11', N'Gravado - Retiro por premio', '9996', 0),
    ('12', N'Gravado - Retiro por donación', '9996', 0), ('13', N'Gravado - Retiro', '9996', 0),
    ('14', N'Gravado - Retiro por publicidad', '9996', 0), ('15', N'Gravado - Bonificaciones', '9996', 0),
    ('16', N'Gravado - Retiro por entrega a trabajadores', '9996', 0), ('17', N'Gravado - IVAP', '1016', 1),
    ('20', N'Exonerado - Operación onerosa', '9997', 1), ('21', N'Exonerado - Transferencia gratuita', '9996', 0),
    ('30', N'Inafecto - Operación onerosa', '9998', 1), ('31', N'Inafecto - Retiro por bonificación', '9996', 0),
    ('32', N'Inafecto - Retiro', '9996', 0), ('33', N'Inafecto - Retiro por muestras médicas', '9996', 0),
    ('34', N'Inafecto - Retiro por convenio colectivo', '9996', 0), ('35', N'Inafecto - Retiro por premio', '9996', 0),
    ('36', N'Inafecto - Retiro por publicidad', '9996', 0), ('37', N'Inafecto - Transferencia gratuita', '9996', 0),
    ('40', N'Exportación de bienes o servicios', '9995', 1))
    AS origen (Codigo, Descripcion, CodigoTributo, Onerosa)
ON destino.Codigo = origen.Codigo
WHEN MATCHED THEN UPDATE SET Descripcion = origen.Descripcion, CodigoTributo = origen.CodigoTributo, Onerosa = origen.Onerosa
WHEN NOT MATCHED THEN INSERT (Codigo, Descripcion, CodigoTributo, Onerosa) VALUES (origen.Codigo, origen.Descripcion, origen.CodigoTributo, origen.Onerosa);

MERGE dbo.CatSunatMotivoNotaCredito AS destino
USING (VALUES ('01', N'Anulación de la operación'), ('02', N'Anulación por error en el RUC'),
    ('03', N'Corrección por error en la descripción'), ('04', N'Descuento global'), ('05', N'Descuento por ítem'),
    ('06', N'Devolución total'), ('07', N'Devolución por ítem'), ('08', N'Bonificación'), ('09', N'Disminución en el valor'),
    ('10', N'Otros conceptos'), ('11', N'Ajustes de operaciones de exportación'), ('12', N'Ajustes afectos al IVAP'),
    ('13', N'Corrección del monto neto pendiente de pago y/o de las fechas de vencimiento o montos de las cuotas'))
    AS origen (Codigo, Descripcion)
ON destino.Codigo = origen.Codigo
WHEN MATCHED THEN UPDATE SET Descripcion = origen.Descripcion
WHEN NOT MATCHED THEN INSERT (Codigo, Descripcion) VALUES (origen.Codigo, origen.Descripcion);

MERGE dbo.CatSunatMotivoNotaDebito AS destino
USING (VALUES ('01', N'Intereses por mora'), ('02', N'Aumento en el valor'), ('03', N'Penalidades / otros conceptos'),
    ('10', N'Ajustes de operaciones de exportación'), ('11', N'Ajustes afectos al IVAP'))
    AS origen (Codigo, Descripcion)
ON destino.Codigo = origen.Codigo
WHEN MATCHED THEN UPDATE SET Descripcion = origen.Descripcion
WHEN NOT MATCHED THEN INSERT (Codigo, Descripcion) VALUES (origen.Codigo, origen.Descripcion);

MERGE dbo.CatSunatTipoPrecio AS destino
USING (VALUES ('01', N'Precio unitario (incluye el IGV)'), ('02', N'Valor referencial unitario en operaciones no onerosas'))
    AS origen (Codigo, Descripcion)
ON destino.Codigo = origen.Codigo
WHEN MATCHED THEN UPDATE SET Descripcion = origen.Descripcion
WHEN NOT MATCHED THEN INSERT (Codigo, Descripcion) VALUES (origen.Codigo, origen.Descripcion);

MERGE dbo.CatSunatTipoOperacion AS destino
USING (VALUES ('0101', N'Venta interna'), ('0112', N'Venta interna - Sustenta gastos deducibles persona natural'),
    ('0113', N'Venta interna - NRUS'), ('0200', N'Exportación de bienes'), ('0401', N'Ventas no domiciliados que no califican como exportación'),
    ('1001', N'Operación sujeta a detracción'), ('1004', N'Operación sujeta a detracción - Servicios de transporte de carga'),
    ('2001', N'Operación sujeta a percepción'))
    AS origen (Codigo, Descripcion)
ON destino.Codigo = origen.Codigo
WHEN MATCHED THEN UPDATE SET Descripcion = origen.Descripcion
WHEN NOT MATCHED THEN INSERT (Codigo, Descripcion) VALUES (origen.Codigo, origen.Descripcion);

MERGE dbo.CatSunatLeyenda AS destino
USING (VALUES ('1000', N'Monto en letras'), ('1002', N'Transferencia gratuita de un bien y/o servicio prestado gratuitamente'),
    ('2000', N'Comprobante de percepción'), ('2006', N'Operación sujeta a detracción'), ('2007', N'Operación sujeta al IVAP'))
    AS origen (Codigo, Descripcion)
ON destino.Codigo = origen.Codigo
WHEN MATCHED THEN UPDATE SET Descripcion = origen.Descripcion
WHEN NOT MATCHED THEN INSERT (Codigo, Descripcion) VALUES (origen.Codigo, origen.Descripcion);

-- Porcentajes referenciales del Anexo de bienes y servicios sujetos al SPOT. Confirmar con el contador antes de emitir.
MERGE dbo.CatSunatDetraccion AS destino
USING (VALUES
    ('001', N'Azúcar y melaza de caña', 10.00, 700.00), ('003', N'Alcohol etílico', 10.00, 700.00),
    ('004', N'Recursos hidrobiológicos', 4.00, 700.00), ('005', N'Maíz amarillo duro', 4.00, 700.00),
    ('007', N'Caña de azúcar', 10.00, 700.00), ('008', N'Madera', 4.00, 700.00), ('009', N'Arena y piedra', 10.00, 700.00),
    ('010', N'Residuos, subproductos, desechos, recortes y desperdicios', 15.00, 700.00),
    ('012', N'Intermediación laboral y tercerización', 12.00, 700.00), ('014', N'Carnes y despojos comestibles', 4.00, 700.00),
    ('016', N'Aceite de pescado', 10.00, 700.00), ('017', N'Harina, polvo y pellets de pescado, crustáceos y moluscos', 4.00, 700.00),
    ('019', N'Arrendamiento de bienes muebles', 10.00, 700.00), ('020', N'Mantenimiento y reparación de bienes muebles', 12.00, 700.00),
    ('021', N'Movimiento de carga', 10.00, 700.00), ('022', N'Otros servicios empresariales', 12.00, 700.00),
    ('024', N'Comisión mercantil', 10.00, 700.00), ('025', N'Fabricación de bienes por encargo', 10.00, 700.00),
    ('026', N'Servicio de transporte de personas', 10.00, 700.00), ('027', N'Servicio de transporte de bienes', 4.00, 400.00),
    ('030', N'Contratos de construcción', 4.00, 700.00), ('031', N'Oro gravado con el IGV', 10.00, 700.00),
    ('032', N'Páprika y otros frutos de los géneros capsicum o pimienta', 10.00, 700.00),
    ('034', N'Minerales metálicos no auríferos', 10.00, 700.00), ('035', N'Bienes exonerados del IGV', 1.50, 700.00),
    ('036', N'Oro y demás minerales metálicos exonerados del IGV', 1.50, 700.00),
    ('037', N'Demás servicios gravados con el IGV', 12.00, 700.00), ('039', N'Minerales no metálicos', 10.00, 700.00),
    ('040', N'Bien inmueble gravado con IGV', 4.00, 700.00), ('041', N'Plomo', 15.00, 700.00))
    AS origen (Codigo, Descripcion, Porcentaje, MontoMinimo)
ON destino.Codigo = origen.Codigo
WHEN MATCHED THEN UPDATE SET Descripcion = origen.Descripcion, Porcentaje = origen.Porcentaje, MontoMinimo = origen.MontoMinimo
WHEN NOT MATCHED THEN INSERT (Codigo, Descripcion, Porcentaje, MontoMinimo) VALUES (origen.Codigo, origen.Descripcion, origen.Porcentaje, origen.MontoMinimo);

MERGE dbo.CatSunatMedioPago AS destino
USING (VALUES ('001', N'Depósito en cuenta'), ('002', N'Giro'), ('003', N'Transferencia de fondos'), ('004', N'Orden de pago'),
    ('005', N'Tarjeta de débito'), ('006', N'Tarjeta de crédito emitida en el país por una empresa del sistema financiero'),
    ('007', N'Cheques con la cláusula de "no negociable", "intransferibles", "no a la orden" u otra equivalente'),
    ('008', N'Efectivo, por operaciones en las que no existe obligación de utilizar medio de pago'),
    ('009', N'Efectivo, en los demás casos'), ('999', N'Otros medios de pago'))
    AS origen (Codigo, Descripcion)
ON destino.Codigo = origen.Codigo
WHEN MATCHED THEN UPDATE SET Descripcion = origen.Descripcion
WHEN NOT MATCHED THEN INSERT (Codigo, Descripcion) VALUES (origen.Codigo, origen.Descripcion);

COMMIT TRANSACTION;
