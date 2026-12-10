-- Firma: FRANCO LARA | Create date: 09/12/2026 | Regulariza la última revisión de presupuestos aprobados sin OC del cliente y conserva su historial. Usa la base seleccionada y detecta candidatos con la regla anterior.
-- Selecciona la base HYT de destino en el editor antes de ejecutar.

SET NOCOUNT ON;
SET XACT_ABORT ON;

-- 0 muestra la vista previa. Para aplicar, indica el Id del usuario HYT responsable y cambia a 1.
DECLARE @Aplicar BIT = 1;
DECLARE @UsuarioId NVARCHAR(128) = '286a242a41364e24abd1973aa215ed83';
DECLARE @CorrelacionId UNIQUEIDENTIFIER = NEWID();

IF @@TRANCOUNT <> 0
    THROW 51900, N'Ejecuta la regularización fuera de una transacción existente.', 1;

BEGIN TRY
    IF OBJECT_ID(N'dbo.PresupuestoRevision', N'U') IS NULL
        OR OBJECT_ID(N'dbo.fn_Presupuesto_Estado', N'IF') IS NULL
        THROW 51902, N'Selecciona una base de SistemaWebHYT antes de ejecutar el script.', 1;

    IF @Aplicar = 1 AND NOT EXISTS (
        SELECT 1 FROM dbo.AspNetUsers AS usuario
        WHERE usuario.Id = @UsuarioId AND usuario.Activo = 1
    )
        THROW 51901, N'Indica el Id de un usuario activo de HYT para la auditoría.', 1;

    BEGIN TRANSACTION;

    SELECT presupuesto.PresupuestoId, presupuesto.NumeroPresupuesto AS NumeroPresupuesto,
        revision.RevisionId, revision.NumeroRevision, revision.FechaEnvio,
        revision.FechaAprobacion, flujo.Estado AS EstadoCalculadoActual,
        CASE WHEN revision.FechaEnvio IS NULL THEN N'BORRADOR' ELSE N'ENVIADO' END AS EstadoNuevo
    INTO #PresupuestosPorRegularizar
    FROM dbo.Presupuesto AS presupuesto WITH (UPDLOCK, HOLDLOCK)
    CROSS APPLY (
        SELECT TOP (1) actual.RevisionId, actual.NumeroRevision, actual.Estado,
            actual.FechaEnvio, actual.FechaAprobacion
        FROM dbo.PresupuestoRevision AS actual WITH (UPDLOCK, HOLDLOCK)
        WHERE actual.PresupuestoId = presupuesto.PresupuestoId
        ORDER BY actual.NumeroRevision DESC
    ) AS revision
    CROSS APPLY dbo.fn_Presupuesto_Estado(presupuesto.PresupuestoId, revision.Estado, revision.FechaEnvio) AS flujo
    WHERE revision.Estado = N'APROBADO'
        AND flujo.Estado NOT IN (N'FACTURADA', N'LISTA_FACTURAR')
        AND NOT EXISTS (
            SELECT 1 FROM dbo.OrdenCompraCliente AS orden WITH (UPDLOCK, HOLDLOCK)
            WHERE orden.PresupuestoId = presupuesto.PresupuestoId
        );

    IF @Aplicar = 1
    BEGIN
        IF EXISTS (
            SELECT 1
            FROM #PresupuestosPorRegularizar AS candidato
            CROSS APPLY dbo.fn_Presupuesto_Estado(candidato.PresupuestoId, candidato.EstadoNuevo, candidato.FechaEnvio) AS flujo
            WHERE flujo.Estado <> candidato.EstadoNuevo
        )
            THROW 51903, N'La base todavía usa una regla que puede mostrar Aceptada con solo una guía. Actualiza primero los módulos de aceptación de HYT y vuelve a ejecutar.', 1;

        DECLARE @Ahora DATETIME2(3) = SYSUTCDATETIME();

        UPDATE revision
        SET revision.Estado = candidato.EstadoNuevo,
            revision.FechaAprobacion = NULL,
            revision.FechaActualizacion = @Ahora,
            revision.UsuarioActualizacion = @UsuarioId
        FROM dbo.PresupuestoRevision AS revision
        INNER JOIN #PresupuestosPorRegularizar AS candidato ON candidato.RevisionId = revision.RevisionId;

        UPDATE presupuesto
        SET presupuesto.FechaActualizacion = @Ahora,
            presupuesto.UsuarioActualizacion = @UsuarioId
        FROM dbo.Presupuesto AS presupuesto
        INNER JOIN #PresupuestosPorRegularizar AS candidato ON candidato.PresupuestoId = presupuesto.PresupuestoId;

        INSERT INTO dbo.EventoAuditoria
            (CorrelacionId, Entidad, RegistroId, Accion, EstadoAnterior, EstadoNuevo, UsuarioId, Motivo, CambiosJson)
        SELECT @CorrelacionId, N'PresupuestoRevision', CONVERT(NVARCHAR(100), candidato.RevisionId),
            N'CAMBIAR_ESTADO', N'APROBADO', candidato.EstadoNuevo, @UsuarioId,
            N'Regularización de aceptación histórica sin OC del cliente.',
            (SELECT candidato.FechaEnvio, candidato.FechaAprobacion AS FechaAprobacionAnterior
             FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES)
        FROM #PresupuestosPorRegularizar AS candidato;
    END;

    COMMIT TRANSACTION;

    SELECT NumeroPresupuesto, PresupuestoId, RevisionId, NumeroRevision, FechaEnvio,
        FechaAprobacion AS FechaAprobacionAnterior, N'APROBADO' AS EstadoAnterior, EstadoCalculadoActual, EstadoNuevo
    FROM #PresupuestosPorRegularizar
    ORDER BY NumeroPresupuesto;

    SELECT DB_NAME() AS BaseDatos, @Aplicar AS Aplicado, COUNT_BIG(1) AS Revisiones,
        CASE WHEN @Aplicar = 1 THEN @CorrelacionId END AS CorrelacionId
    FROM #PresupuestosPorRegularizar;

    DROP TABLE #PresupuestosPorRegularizar;
END TRY
BEGIN CATCH
    IF XACT_STATE() <> 0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
