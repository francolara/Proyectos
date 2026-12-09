# =============================================
# Author:        FRANCO LARA
# Create date:   05/12/2026
# Description:   Despliega SistemaWebAdmFralsetech en el SQL Server local (autenticación de Windows).
#                Es idempotente: crea lo que falta y actualiza SPs. Script/006 se ejecuta con -ConfiguracionInicial
#                después de crear el administrador inicial. Incluye productos, cotizaciones, comprobantes y envíos SUNAT.
#                Con -GenerarPaquete <ruta.sql> no ejecuta nada: arma un solo script, en el mismo orden, para producción
#                (docker exec -i fralse-sqlserver sqlcmd ... < paquete.sql).
# =============================================
param(
    [string]$Servidor = '.\SQLEXPRESS',
    [string]$BaseDatos = 'SistemaWebAdmFralsetech',
    [switch]$ConfiguracionInicial,
    [string]$GenerarPaquete
)
$ErrorActionPreference = 'Stop'
$raiz = $PSScriptRoot

$paquete = if ($GenerarPaquete) { [Text.StringBuilder]::new(":on error exit`r`nSET NOCOUNT ON;`r`nGO`r`n") } else { $null }
function Invoke-Archivo([string]$Ruta, [string]$Destino) {
    Write-Host "  $([IO.Path]::GetFileName($Ruta))"
    if ($paquete) {
        $nombre = if ($Destino -eq 'master') { 'master' } else { $BaseDatos }
        [void]$paquete.Append("-- ==== $([IO.Path]::GetFileName($Ruta)) ====`r`nUSE [$nombre];`r`nGO`r`n")
        [void]$paquete.Append(([IO.File]::ReadAllText($Ruta)).TrimStart([char]0xFEFF).TrimEnd()).Append("`r`nGO`r`n")
        return
    }
    & sqlcmd -S $Servidor -E -C -b -I -f 65001 -d $Destino -i $Ruta
    if ($LASTEXITCODE -ne 0) { throw "Falló $Ruta" }
}

if ($ConfiguracionInicial) {
    Invoke-Archivo (Join-Path $raiz 'Script\006_ConfiguracionEmpresaInicial.sql') $BaseDatos
    return
}

Write-Host 'Base de datos'
Invoke-Archivo (Join-Path $raiz 'Script\001_CrearBaseDatos.sql') 'master'

$tablas = 'AspNetUsers','AspNetRoles','AspNetUserRoles','Permiso','RolPermiso','EventoAuditoria',
    'UbigeoDepartamentos','UbigeoProvincias','UbigeoDistritos','Moneda','CatSunatTipoComprobante','CatSunatTipoDocIdentidad',
    'CatSunatUnidadMedida','CatSunatTributo','CatSunatAfectacionIGV','CatSunatMotivoNotaCredito','CatSunatMotivoNotaDebito',
    'CatSunatTipoPrecio','CatSunatTipoOperacion','CatSunatLeyenda','CatSunatDetraccion','CatSunatMedioPago','TasaIGV',
    'ConfiguracionEmpresa','FirmaDocumento','SerieComprobante','CotizacionCorrelativo','Cliente','ContactoCliente','TipoCambio',
    'ProductoServicio','Cotizacion','CotizacionItem','CotizacionHito','CotizacionSeccion','Comprobante','ComprobanteItem',
    'ComprobanteCuota','EnvioSunat','ResumenSunat','ResumenSunatDetalle'
Write-Host 'Tablas'
foreach ($tabla in $tablas) { Invoke-Archivo (Join-Path $raiz "Tablas\$tabla.sql") $BaseDatos }

Write-Host 'Datos iniciales'
foreach ($script in '002_CatalogosSunat','003_SeguridadInicial','004_ParametrosIniciales','005_Ubigeo','007_PermisosComercialFacturacion') {
    Invoke-Archivo (Join-Path $raiz "Script\$script.sql") $BaseDatos
}

Write-Host 'Funciones y procedimientos'
Invoke-Archivo (Join-Path $raiz 'StoreProcedure\fn_AdmPermiso.sql') $BaseDatos
Invoke-Archivo (Join-Path $raiz 'StoreProcedure\spu_RegistrarAuditoria.sql') $BaseDatos
Get-ChildItem (Join-Path $raiz 'StoreProcedure') -Filter 'spu_*.sql' |
    Where-Object Name -ne 'spu_RegistrarAuditoria.sql' | Sort-Object Name |
    ForEach-Object { Invoke-Archivo $_.FullName $BaseDatos }

if ($paquete) {
    [IO.File]::WriteAllText($GenerarPaquete, $paquete.ToString(), [Text.UTF8Encoding]::new($false))
    Write-Host "Paquete generado: $GenerarPaquete (no se ejecutó nada)"
    return
}
Write-Host "Listo: $BaseDatos en $Servidor"
