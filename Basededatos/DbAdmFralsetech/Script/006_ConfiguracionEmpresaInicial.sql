-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Datos iniciales de FRALSE TECH S.A.C. y series (requiere administrador inicial). Idempotente.
-- =============================================
SET NOCOUNT ON;
SET XACT_ABORT ON;
DECLARE @Administrador NVARCHAR(128) =
(
    SELECT TOP (1) usuario.Id FROM dbo.AspNetUsers AS usuario
    INNER JOIN dbo.AspNetUserRoles AS asignacion ON asignacion.UserId = usuario.Id
    WHERE asignacion.RoleId = N'ADM-ADMIN' AND usuario.Activo = 1
    ORDER BY usuario.FechaRegistro
);
IF @Administrador IS NULL
    THROW 51900, N'Primero crea el administrador inicial.', 1;
BEGIN TRANSACTION;
IF NOT EXISTS (SELECT 1 FROM dbo.ConfiguracionEmpresa AS empresa WHERE empresa.Id = 1)
    INSERT INTO dbo.ConfiguracionEmpresa (Id, Ruc, RazonSocial, NombreComercial, CodigoEstablecimiento, SubtituloCotizacion,
        ConsideracionesCotizacion, ValidezCotizacionDias, AmbienteSunat, UsuarioRegistro)
    VALUES (1, N'00000000000', N'FRALSE TECH S.A.C.', N'FralseTech', '0000',
        N'DESARROLLO DE SOFTWARE, SOPORTE TÉCNICO, INFRAESTRUCTURA Y CONSULTORÍA TI',
        N'1. Los precios están expresados en la moneda indicada y no incluyen IGV, salvo indicación expresa.' + NCHAR(13) + NCHAR(10) +
        N'2. La propuesta es válida por el plazo indicado en la cotización.' + NCHAR(13) + NCHAR(10) +
        N'3. Cualquier requerimiento fuera del alcance descrito se cotizará por separado.',
        15, N'BETA', @Administrador);
MERGE dbo.SerieComprobante AS destino
USING (VALUES ('01', N'F001'), ('03', N'B001'), ('07', N'FC01'), ('07', N'BC01')) AS origen (Tipo, Serie)
ON destino.Tipo = origen.Tipo AND destino.Serie = origen.Serie
WHEN NOT MATCHED THEN INSERT (Tipo, Serie, UsuarioRegistro) VALUES (origen.Tipo, origen.Serie, @Administrador);
COMMIT TRANSACTION;
