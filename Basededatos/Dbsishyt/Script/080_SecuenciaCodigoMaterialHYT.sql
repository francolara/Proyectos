-- Firma: FRANCO LARA | Create date: 30/11/2026 | Separa el correlativo de materiales y continúa desde los códigos existentes.
USE [SistemaWebHYT];
GO
IF OBJECT_ID(N'dbo.SecuenciaCodigoMaterial',N'SO') IS NULL
BEGIN
    DECLARE @Inicio BIGINT;
    SELECT @Inicio=COALESCE(MAX(TRY_CONVERT(BIGINT,SUBSTRING(material.CodigoInterno,5,60))),0)+1
    FROM dbo.ServicioMaterial AS material WHERE material.CodigoInterno LIKE N'MAT-%';
    DECLARE @Comando NVARCHAR(300)=CONCAT(N'CREATE SEQUENCE dbo.SecuenciaCodigoMaterial AS BIGINT START WITH ',
        @Inicio,N' INCREMENT BY 1 NO CYCLE NO CACHE;');
    EXEC sys.sp_executesql @Comando;
END;
GO
