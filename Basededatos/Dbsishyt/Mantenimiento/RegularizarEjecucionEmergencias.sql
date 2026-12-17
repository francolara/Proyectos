-- Firma: FRANCO LARA | Create date: 17/12/2026 | Omite las emergencias eliminadas.
-- Firma: FRANCO LARA | Create date: 09/12/2026 | Registra ejecuciones históricas de emergencia usando la fecha guardada en la última revisión del presupuesto.
-- Selecciona la base HYT de destino. 0 muestra la vista previa y 1 aplica con un usuario activo de HYT.
SET NOCOUNT ON;
SET XACT_ABORT ON;

DECLARE @Aplicar BIT = 1;
DECLARE @UsuarioId NVARCHAR(128) = '286a242a41364e24abd1973aa215ed83';
DECLARE @CorrelacionId UNIQUEIDENTIFIER = NEWID();

IF @@TRANCOUNT <> 0
    THROW 51910, N'Ejecuta la regularización fuera de una transacción existente.', 1;

IF OBJECT_ID(N'dbo.PresupuestoRevision', N'U') IS NULL OR OBJECT_ID(N'dbo.Ejecucion', N'U') IS NULL
    THROW 51911, N'Selecciona la base de SistemaWebHYT antes de ejecutar.', 1;

BEGIN TRY
    IF @Aplicar = 1 AND NOT EXISTS (
        SELECT 1 FROM dbo.AspNetUsers AS usuario
        WHERE usuario.Id = @UsuarioId AND usuario.Activo = 1
    )
        THROW 51912, N'Indica el Id de un usuario activo de HYT para la auditoría.', 1;

    BEGIN TRANSACTION;

    SELECT presupuesto.PresupuestoId, presupuesto.NumeroPresupuesto, presupuesto.Descripcion,
        actual.RevisionId, actual.FechaEjecucion, NULLIF(TRIM(actual.Encargado), N'') AS Responsable
    INTO #EmergenciasPorRegularizar
    FROM dbo.Presupuesto AS presupuesto WITH (UPDLOCK, HOLDLOCK)
    CROSS APPLY (
        SELECT TOP (1) revision.RevisionId, revision.FechaEjecucion, revision.Estado, revision.Encargado
        FROM dbo.PresupuestoRevision AS revision WITH (UPDLOCK, HOLDLOCK)
        WHERE revision.PresupuestoId = presupuesto.PresupuestoId
        ORDER BY revision.NumeroRevision DESC
    ) AS actual
    WHERE presupuesto.FechaEliminacion IS NULL AND presupuesto.TipoAtencion = N'EMERGENCIA'
        AND actual.FechaEjecucion IS NOT NULL
        AND actual.Estado NOT IN (N'CANCELADO', N'RECHAZADO', N'VENCIDO')
        AND NOT EXISTS (
            SELECT 1 FROM dbo.Ejecucion AS ejecucion WITH (UPDLOCK, HOLDLOCK)
            WHERE ejecucion.PresupuestoId = presupuesto.PresupuestoId
        );

    IF @Aplicar = 1
    BEGIN
        DECLARE @Creadas TABLE (PresupuestoId BIGINT PRIMARY KEY, EjecucionId BIGINT NOT NULL);

        INSERT INTO dbo.Ejecucion
            (PresupuestoId, Responsable, FechaInicioReal, FechaTerminoReal, Descripcion, Estado, UsuarioRegistro)
        OUTPUT inserted.PresupuestoId, inserted.EjecucionId INTO @Creadas (PresupuestoId, EjecucionId)
        SELECT candidato.PresupuestoId, candidato.Responsable, candidato.FechaEjecucion,
            candidato.FechaEjecucion, candidato.Descripcion, N'TERMINADA', @UsuarioId
        FROM #EmergenciasPorRegularizar AS candidato;

        INSERT INTO dbo.EventoAuditoria
            (CorrelacionId, Entidad, RegistroId, Accion, EstadoAnterior, EstadoNuevo, UsuarioId, Motivo, CambiosJson)
        SELECT @CorrelacionId, N'Ejecucion', CONVERT(NVARCHAR(100), creada.EjecucionId),
            N'CREAR', NULL, N'TERMINADA', @UsuarioId, N'Registro automático al guardar la cotización de emergencia.',
            (SELECT candidato.RevisionId, candidato.Responsable, candidato.FechaEjecucion AS FechaInicioReal,
                candidato.FechaEjecucion AS FechaTerminoReal, candidato.Descripcion, N'Regularización histórica' AS Origen
             FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES)
        FROM @Creadas AS creada
        INNER JOIN #EmergenciasPorRegularizar AS candidato ON candidato.PresupuestoId = creada.PresupuestoId;

        UPDATE presupuesto
        SET presupuesto.FechaActualizacion = SYSUTCDATETIME(),
            presupuesto.UsuarioActualizacion = @UsuarioId
        FROM dbo.Presupuesto AS presupuesto
        INNER JOIN @Creadas AS creada ON creada.PresupuestoId = presupuesto.PresupuestoId;
    END;

    COMMIT TRANSACTION;

    SELECT NumeroPresupuesto, PresupuestoId, RevisionId, FechaEjecucion, Responsable,
        N'TERMINADA' AS EstadoEjecucion
    FROM #EmergenciasPorRegularizar
    ORDER BY NumeroPresupuesto;

    SELECT DB_NAME() AS BaseDatos, @Aplicar AS Aplicado, COUNT_BIG(1) AS Presupuestos,
        CASE WHEN @Aplicar = 1 THEN @CorrelacionId END AS CorrelacionId
    FROM #EmergenciasPorRegularizar;

    DROP TABLE #EmergenciasPorRegularizar;
END TRY
BEGIN CATCH
    IF XACT_STATE() <> 0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
