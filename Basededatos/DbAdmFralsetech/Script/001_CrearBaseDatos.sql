-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Crea la base SistemaWebAdmFralsetech si no existe (ejecutar desde master).
-- =============================================
IF DB_ID(N'SistemaWebAdmFralsetech') IS NULL
    CREATE DATABASE SistemaWebAdmFralsetech COLLATE Modern_Spanish_CI_AS;
GO
ALTER DATABASE SistemaWebAdmFralsetech SET READ_COMMITTED_SNAPSHOT ON WITH ROLLBACK IMMEDIATE;
