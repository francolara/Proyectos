-- Firma: FRANCO LARA | Create date: 04/12/2026 | Registra el envío y la aceptación automática si el expediente ya tiene guía vigente.
-- Firma: FRANCO LARA | Create date: 02/12/2026 | Exige fecha y observación para Enviada desde Registrado y No Ganada desde Enviada. Guarda y audita la hora indicada de envío.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/11/2026
-- Description:   Transiciones auditadas y regularización de emergencia con OC sin modificar contenido.
-- =============================================
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   06/11/2026
-- Description:   Retira VENCIDO; reenvío de observado y motivo en observación, rechazo o cancelación. Guía sin flujo de estados.
-- =============================================
-- Firma: FRANCO LARA | Create date: 07/11/2026 | Comprueba el permiso específico del perfil antes de realizar la acción.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_Presupuesto_CambiarEstado
    @UsuarioId NVARCHAR(128),@CorrelacionId UNIQUEIDENTIFIER,@PresupuestoId BIGINT,@RevisionId BIGINT,
    @VersionOriginal BINARY(8),@VersionPresupuesto BINARY(8),@NuevoEstado NVARCHAR(20),
    @FechaEvento DATE,@Responsable NVARCHAR(150),@Motivo NVARCHAR(2000)=NULL,@HoraEnvio TIME(0)=NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT=0;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId,N'PRESUPUESTOS.CAMBIAR_ESTADO') = 0
            THROW 51700,N'[HYT_PERMISO] No tiene permiso para esta acción.',1;
        IF @@TRANCOUNT<>0 THROW 51302,N'[HYT_VALIDACION] La operación administra su transacción.',1;
        IF NOT EXISTS (SELECT 1 FROM dbo.AspNetUsers AS usuario
            INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId=usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId
            WHERE usuario.Id=@UsuarioId AND usuario.Activo=1 AND permiso.CodigoPermiso=N'PRESUPUESTOS.EDITAR')
            THROW 51300,N'[HYT_PERMISO] No tiene permiso para cambiar el estado.',1;
        IF @FechaEvento IS NULL OR NULLIF(LTRIM(RTRIM(@Responsable)),N'') IS NULL OR @NuevoEstado IS NULL
            THROW 51318,N'[HYT_VALIDACION] Indica fecha y responsable de la acción.',1;
        IF NULLIF(LTRIM(RTRIM(@Motivo)),N'') IS NULL
            THROW 51318,N'[HYT_VALIDACION] Indica la observación del cambio de estado.',1;
        BEGIN TRANSACTION;
        SET @Propia=1;
        IF NOT EXISTS (SELECT 1 FROM dbo.Presupuesto AS p WITH (UPDLOCK,HOLDLOCK) WHERE p.PresupuestoId=@PresupuestoId AND p.VersionFila=@VersionPresupuesto)
            THROW 51309,N'[HYT_CONCURRENCIA] El presupuesto cambió. Vuelve a consultarlo.',1;
        DECLARE @Estado NVARCHAR(20),@Empresa NVARCHAR(MAX),@Moneda NVARCHAR(3),@Total DECIMAL(19,2),@FechaEnvio DATE,@EstadoComercial NVARCHAR(20);
        SELECT @Estado=r.Estado,@FechaEnvio=r.FechaEnvio,@Empresa=r.EmpresaSnapshotJson,@Moneda=r.CodigoMoneda,@Total=r.Total
        FROM dbo.PresupuestoRevision AS r WITH (UPDLOCK,HOLDLOCK)
        WHERE r.RevisionId=@RevisionId AND r.PresupuestoId=@PresupuestoId AND r.VersionFila=@VersionOriginal;
        IF @Estado IS NULL THROW 51309,N'[HYT_CONCURRENCIA] La revisión cambió o no pertenece al presupuesto.',1;
        IF EXISTS (SELECT 1 FROM dbo.PresupuestoRevision AS r WHERE r.PresupuestoId=@PresupuestoId AND r.NumeroRevision>(SELECT origen.NumeroRevision FROM dbo.PresupuestoRevision AS origen WHERE origen.RevisionId=@RevisionId))
            THROW 51319,N'[HYT_VALIDACION] Solo se cambia el estado de la última revisión.',1;
        SELECT @EstadoComercial=flujo.Estado FROM dbo.fn_Presupuesto_Estado(@PresupuestoId,@Estado,@FechaEnvio) AS flujo;
        IF NOT ((@EstadoComercial=N'BORRADOR' AND @NuevoEstado=N'ENVIADO')
            OR (@EstadoComercial=N'ENVIADO' AND @NuevoEstado=N'CANCELADO'))
            THROW 51319,N'[HYT_VALIDACION] Solo puedes marcar Enviada desde Registrado o No Ganada desde Enviada.',1;
        IF @NuevoEstado=N'ENVIADO'
        BEGIN
            IF @Total IS NULL OR NOT EXISTS (SELECT 1 FROM dbo.PresupuestoPartida AS linea WHERE linea.RevisionId=@RevisionId)
                OR EXISTS (SELECT 1 FROM dbo.PresupuestoPartida AS linea WHERE linea.RevisionId=@RevisionId AND (linea.Total IS NULL OR linea.PrecioUnitario IS NULL OR linea.CodigoMonedaOrigen<>@Moneda))
                THROW 51321,N'[HYT_VALIDACION] Completa las partidas y los precios en la moneda elegida antes de enviar.',1;
            IF ISJSON(@Empresa)<>1 OR @Empresa IS NULL OR NULLIF(JSON_VALUE(@Empresa,N'$.Ruc'),N'') IS NULL OR NULLIF(JSON_VALUE(@Empresa,N'$.RazonSocial'),N'') IS NULL
                THROW 51321,N'[HYT_VALIDACION] Configura los datos de HYT y vuelve a guardar el borrador antes de enviar.',1;
        END;
        DECLARE @GuiaPreviaId BIGINT, @FechaAceptacion DATE;
        IF @NuevoEstado=N'ENVIADO'
            SELECT @GuiaPreviaId=guia.GuiaId FROM dbo.GuiaConformidad AS guia WITH (HOLDLOCK)
            WHERE guia.PresupuestoId=@PresupuestoId AND guia.Estado<>N'ANULADA';
        IF @GuiaPreviaId IS NOT NULL SET @FechaAceptacion=CONVERT(DATE,DATEADD(HOUR,-5,SYSUTCDATETIME()));
        IF @NuevoEstado<>N'ENVIADO' SET @HoraEnvio=NULL;
        UPDATE dbo.PresupuestoRevision SET Estado=CASE WHEN @GuiaPreviaId IS NOT NULL THEN N'APROBADO' ELSE @NuevoEstado END,
            FechaAprobacion=COALESCE(@FechaAceptacion,FechaAprobacion),FechaEnvio=CASE WHEN @NuevoEstado=N'ENVIADO' THEN @FechaEvento ELSE FechaEnvio END,
            HoraEnvio=CASE WHEN @NuevoEstado=N'ENVIADO' THEN @HoraEnvio ELSE HoraEnvio END,
            FechaActualizacion=SYSUTCDATETIME(),UsuarioActualizacion=@UsuarioId WHERE RevisionId=@RevisionId;
        UPDATE dbo.Presupuesto SET FechaActualizacion=SYSUTCDATETIME(),UsuarioActualizacion=@UsuarioId WHERE PresupuestoId=@PresupuestoId;
        DECLARE @Registro NVARCHAR(100)=CONVERT(NVARCHAR(100),@RevisionId),@FechaReal DATETIME2(3)=CONVERT(DATETIME2(3),@FechaEvento),
            @MotivoAudit NVARCHAR(1000)=LEFT(@Motivo,1000),@Detalle NVARCHAR(MAX);
        SET @Detalle=(SELECT @EstadoComercial AS EstadoAnterior,@NuevoEstado AS EstadoNuevo,@FechaEvento AS FechaEvento,@HoraEnvio AS HoraEnvio,@Responsable AS Responsable,@Motivo AS Observacion FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES);
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@CorrelacionId,N'PresupuestoRevision',@Registro,N'CAMBIAR_ESTADO',@EstadoComercial,@NuevoEstado,@FechaReal,@MotivoAudit,@Detalle;
        IF @GuiaPreviaId IS NOT NULL
        BEGIN
            SET @Detalle=(SELECT N'ENVIADO' AS EstadoAnterior,N'APROBADO' AS EstadoNuevo,
                @FechaAceptacion AS FechaEvento,N'GUIA' AS TipoDocumento,@GuiaPreviaId AS DocumentoId
                FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES);
            EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@CorrelacionId,N'PresupuestoRevision',@Registro,N'CAMBIAR_ESTADO',
                N'ENVIADO',N'APROBADO',NULL,N'Aceptación automática al confirmar el envío con guía vigente.',@Detalle;
        END;
        COMMIT TRANSACTION;
        SELECT p.PresupuestoId,r.RevisionId,p.VersionFila AS VersionPresupuesto,r.VersionFila AS VersionRevision,r.Estado
        FROM dbo.Presupuesto AS p INNER JOIN dbo.PresupuestoRevision AS r ON r.PresupuestoId=p.PresupuestoId AND r.RevisionId=@RevisionId WHERE p.PresupuestoId=@PresupuestoId;
    END TRY
    BEGIN CATCH
        IF @Propia=1 AND XACT_STATE()<>0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO
