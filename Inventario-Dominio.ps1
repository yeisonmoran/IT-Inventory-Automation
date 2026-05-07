# =============================================================================
# INVENTARIO AUTOMATICO DE EQUIPOS - DOMINIO ACTIVE DIRECTORY
# =============================================================================
# Requisitos:
#   - Ejecutar como Administrador de Dominio
#   - PowerShell 5.1 o superior
#   - Modulo ActiveDirectory instalado (RSAT)
#   - WinRM habilitado en los equipos remotos
#
# Uso:
#   .\Inventario-Dominio.ps1
#   .\Inventario-Dominio.ps1 -OU "OU=Laptops,DC=empresa,DC=com"
#   .\Inventario-Dominio.ps1 -Equipos "PC01","PC02","PC03"
# =============================================================================

param(
    [string]$OU = "",                          # OU especifica (opcional)
    [string[]]$Equipos = @(),                  # Lista manual de equipos (opcional)
    [string]$Salida = "Inventario_$(Get-Date -Format 'yyyyMMdd_HHmm').csv",
    [int]$TimeoutSegundos = 30,
    [switch]$SoloActivos                       # Solo equipos encendidos/alcanzables
)

# ─── Colores de consola ───────────────────────────────────────────────────────
function Write-Info  ($m) { Write-Host "  [INFO]  $m" -ForegroundColor Cyan }
function Write-Ok    ($m) { Write-Host "  [OK]    $m" -ForegroundColor Green }
function Write-Warn  ($m) { Write-Host "  [WARN]  $m" -ForegroundColor Yellow }
function Write-Err   ($m) { Write-Host "  [ERROR] $m" -ForegroundColor Red }

Write-Host ""
Write-Host "============================================================" -ForegroundColor Blue
Write-Host "  INVENTARIO AUTOMATICO - ACTIVE DIRECTORY" -ForegroundColor Blue
Write-Host "============================================================" -ForegroundColor Blue
Write-Host ""

# ─── Verificar modulo AD ──────────────────────────────────────────────────────
if (-not (Get-Module -ListAvailable -Name ActiveDirectory)) {
    Write-Err "Modulo ActiveDirectory no encontrado."
    Write-Err "Instala RSAT: Add-WindowsCapability -Online -Name Rsat.ActiveDirectory.DS-LDS.Tools~~~~0.0.1.0"
    exit 1
}
Import-Module ActiveDirectory -ErrorAction SilentlyContinue

# ─── Obtener lista de equipos ─────────────────────────────────────────────────
Write-Info "Obteniendo lista de equipos del dominio..."

if ($Equipos.Count -gt 0) {
    $listaEquipos = $Equipos
    Write-Info "Usando lista manual: $($listaEquipos.Count) equipos"
} elseif ($OU -ne "") {
    $listaEquipos = (Get-ADComputer -Filter {OperatingSystem -like "Windows*"} -SearchBase $OU `
                     -Properties Name | Select-Object -ExpandProperty Name)
    Write-Info "Equipos en OU '$OU': $($listaEquipos.Count)"
} else {
    $listaEquipos = (Get-ADComputer -Filter {OperatingSystem -like "Windows*"} `
                     -Properties Name | Select-Object -ExpandProperty Name)
    Write-Info "Total equipos Windows en el dominio: $($listaEquipos.Count)"
}

if ($listaEquipos.Count -eq 0) {
    Write-Warn "No se encontraron equipos. Verifica permisos o el filtro de OU."
    exit
}

# ─── Funcion principal de consulta ────────────────────────────────────────────
function Get-InfoEquipo {
    param([string]$NombreEquipo)

    $resultado = [PSCustomObject]@{
        Nombre_Equipo    = $NombreEquipo
        Estado_Red       = "Sin respuesta"
        Usuario_Activo   = ""
        Sistema_Operativo= ""
        Version_SO       = ""
        Fabricante       = ""
        Modelo           = ""
        Serial           = ""
        Procesador       = ""
        Nucleos_CPU      = ""
        RAM_GB           = ""
        Disco_C_Total_GB = ""
        Disco_C_Libre_GB = ""
        Tipo_Disco       = ""
        IP               = ""
        MAC              = ""
        Ultimo_Inicio    = ""
        BIOS_Version     = ""
        Arquitectura     = ""
        Fecha_Consulta   = (Get-Date -Format "dd/MM/yyyy HH:mm")
        Error_Detalle    = ""
    }

    # Ping rapido
    $ping = Test-Connection -ComputerName $NombreEquipo -Count 1 -Quiet -ErrorAction SilentlyContinue
    if (-not $ping) {
        $resultado.Estado_Red = "Apagado / Inaccesible"
        return $resultado
    }

    $resultado.Estado_Red = "En linea"

    try {
        # Sesion remota con timeout
        $sesionOpciones = New-CimSessionOption -Protocol Wsman
        $sesion = New-CimSession -ComputerName $NombreEquipo `
                  -OperationTimeoutSec $TimeoutSegundos `
                  -SessionOption $sesionOpciones -ErrorAction Stop

        # Sistema Operativo
        $so = Get-CimInstance -CimSession $sesion -ClassName Win32_OperatingSystem
        $resultado.Sistema_Operativo = $so.Caption
        $resultado.Version_SO        = $so.Version
        $resultado.Arquitectura      = $so.OSArchitecture
        $resultado.Ultimo_Inicio     = $so.LastBootUpTime.ToString("dd/MM/yyyy HH:mm")

        # Usuario activo (sesion interactiva)
        $explorerProcess = Get-CimInstance -CimSession $sesion `
            -ClassName Win32_Process -Filter "Name='explorer.exe'" | Select-Object -First 1
        if ($explorerProcess) {
            $owner = Invoke-CimMethod -CimSession $sesion -InputObject $explorerProcess `
                     -MethodName GetOwner
            $resultado.Usuario_Activo = if ($owner.Domain) { "$($owner.Domain)\$($owner.User)" } else { $owner.User }
        }

        # Equipo (fabricante, modelo, serial)
        $cs = Get-CimInstance -CimSession $sesion -ClassName Win32_ComputerSystem
        $bios = Get-CimInstance -CimSession $sesion -ClassName Win32_BIOS
        $resultado.Fabricante    = $cs.Manufacturer.Trim()
        $resultado.Modelo        = $cs.Model.Trim()
        $resultado.Serial        = $bios.SerialNumber.Trim()
        $resultado.BIOS_Version  = $bios.SMBIOSBIOSVersion

        # Procesador
        $cpu = Get-CimInstance -CimSession $sesion -ClassName Win32_Processor | Select-Object -First 1
        $resultado.Procesador  = $cpu.Name.Trim()
        $resultado.Nucleos_CPU = $cpu.NumberOfLogicalProcessors

        # RAM
        $ram = [math]::Round(($cs.TotalPhysicalMemory / 1GB), 0)
        $resultado.RAM_GB = $ram

        # Disco C:
        $disco = Get-CimInstance -CimSession $sesion -ClassName Win32_LogicalDisk `
                 -Filter "DeviceID='C:'" | Select-Object -First 1
        if ($disco) {
            $resultado.Disco_C_Total_GB = [math]::Round($disco.Size / 1GB, 0)
            $resultado.Disco_C_Libre_GB = [math]::Round($disco.FreeSpace / 1GB, 0)
        }

        # Tipo de disco (SSD vs HDD) - requiere Win8+
        try {
            $discoFisico = Get-CimInstance -CimSession $sesion `
                -ClassName MSFT_PhysicalDisk -Namespace root\Microsoft\Windows\Storage `
                | Select-Object -First 1
            $resultado.Tipo_Disco = switch ($discoFisico.MediaType) {
                3 { "HDD" }; 4 { "SSD" }; 5 { "SCM" }; default { "Desconocido" }
            }
        } catch {
            $resultado.Tipo_Disco = "N/D"
        }

        # Red - IP y MAC
        $nic = Get-CimInstance -CimSession $sesion -ClassName Win32_NetworkAdapterConfiguration `
               -Filter "IPEnabled=True" | Select-Object -First 1
        if ($nic) {
            $resultado.IP  = ($nic.IPAddress | Where-Object { $_ -match '^\d+\.\d+\.\d+\.\d+$' }) -join ", "
            $resultado.MAC = $nic.MACAddress
        }

        Remove-CimSession $sesion -ErrorAction SilentlyContinue

    } catch {
        $resultado.Estado_Red   = "Error WMI"
        $resultado.Error_Detalle = $_.Exception.Message -replace "`n"," "
    }

    return $resultado
}

# ─── Bucle principal ──────────────────────────────────────────────────────────
$inventario = [System.Collections.Generic.List[object]]::new()
$total      = $listaEquipos.Count
$contador   = 0
$exitosos   = 0
$fallidos   = 0

Write-Host ""
Write-Info "Iniciando consulta remota... (puede tardar varios minutos)"
Write-Host ""

foreach ($equipo in $listaEquipos) {
    $contador++
    $porcentaje = [math]::Round(($contador / $total) * 100)
    Write-Progress -Activity "Consultando equipos..." `
                   -Status "$contador de $total - $equipo" `
                   -PercentComplete $porcentaje

    $info = Get-InfoEquipo -NombreEquipo $equipo

    if ($info.Estado_Red -eq "En linea") {
        Write-Ok "$equipo  → $($info.Usuario_Activo)  |  $($info.Fabricante) $($info.Modelo)  |  RAM: $($info.RAM_GB) GB"
        $exitosos++
    } else {
        Write-Warn "$equipo  → $($info.Estado_Red)"
        $fallidos++
    }

    $inventario.Add($info)

    # Guardar progresivamente (cada 10 equipos)
    if ($contador % 10 -eq 0) {
        $inventario | Export-Csv -Path $Salida -NoTypeInformation -Encoding UTF8 -Force
    }
}

Write-Progress -Activity "Consulta completada" -Completed

# ─── Guardar CSV final ────────────────────────────────────────────────────────
$inventario | Export-Csv -Path $Salida -NoTypeInformation -Encoding UTF8 -Force

Write-Host ""
Write-Host "============================================================" -ForegroundColor Blue
Write-Info "Consulta finalizada"
Write-Ok   "Equipos exitosos : $exitosos"
Write-Warn "Sin respuesta    : $fallidos"
Write-Info "Archivo guardado : $Salida"
Write-Host "============================================================" -ForegroundColor Blue
Write-Host ""
Write-Host "  TIP: Abre el CSV en Excel y combina con tu plantilla" -ForegroundColor Gray
Write-Host "       de inventario para agregar estado y observaciones." -ForegroundColor Gray
Write-Host ""
