# =============================================================================
# REPORTE DE EQUIPO - EJECUCION LOCAL (sin dominio)
# =============================================================================
# Para equipos en otras ciudades / sedes sin Active Directory
#
# INSTRUCCIONES PARA EL USUARIO:
#   1. Haz clic derecho sobre este archivo
#   2. Selecciona "Ejecutar con PowerShell"
#   3. Si aparece una advertencia de seguridad, haz clic en "Ejecutar de todas formas"
#   4. Espera unos segundos hasta que aparezca "ENVIADO CORRECTAMENTE"
#
# CONFIGURACION (editar antes de distribuir):
# =============================================================================

$Config = @{
    # Carpeta de red compartida donde se guardan los reportes
    # Ejemplo: "\\servidor-ti\inventario\reportes"
    CarpetaDestino  = "\\SERVIDOR-TI\Inventario\Reportes"

    # Alternativa: enviar por email (dejar vacio si usas carpeta de red)
    EmailDestino    = ""                          # "ti@empresa.com"
    EmailSMTP       = ""                          # "smtp.empresa.com"
    EmailPuerto     = 587
    EmailUsuario    = ""                          # "inventario@empresa.com"
    EmailPassword   = ""                          # (o usar credenciales seguras)

    # Nombre de la empresa (para el nombre del archivo)
    Empresa         = "MiEmpresa"
}

# ─── Interfaz visual ──────────────────────────────────────────────────────────
Clear-Host
Write-Host ""
Write-Host "  ╔══════════════════════════════════════════════╗" -ForegroundColor Blue
Write-Host "  ║     REPORTE DE EQUIPO - SOPORTE TECNICO      ║" -ForegroundColor Blue
Write-Host "  ║     Por favor espera unos segundos...        ║" -ForegroundColor Blue
Write-Host "  ╚══════════════════════════════════════════════╝" -ForegroundColor Blue
Write-Host ""

# ─── Solicitar datos del usuario ─────────────────────────────────────────────
Write-Host "  Antes de continuar necesitamos algunos datos:" -ForegroundColor Yellow
Write-Host ""

$nombreUsuario = Read-Host "  Tu nombre completo"
$cargo         = Read-Host "  Tu cargo"
$area          = Read-Host "  Tu area o departamento"
$ciudad        = Read-Host "  Ciudad / sede donde trabajas"
$estadoEquipo  = Read-Host "  Estado del equipo (Bueno / Regular / Malo)"
$observaciones = Read-Host "  Observaciones (deja vacio si no hay)"

Write-Host ""
Write-Host "  Recopilando informacion del equipo..." -ForegroundColor Cyan

# ─── Recopilar informacion del sistema ───────────────────────────────────────
try {
    $so     = Get-CimInstance -ClassName Win32_OperatingSystem
    $cs     = Get-CimInstance -ClassName Win32_ComputerSystem
    $bios   = Get-CimInstance -ClassName Win32_BIOS
    $cpu    = Get-CimInstance -ClassName Win32_Processor | Select-Object -First 1
    $disco  = Get-CimInstance -ClassName Win32_LogicalDisk -Filter "DeviceID='C:'" | Select-Object -First 1
    $nic    = Get-CimInstance -ClassName Win32_NetworkAdapterConfiguration -Filter "IPEnabled=True" | Select-Object -First 1

    # Tipo de disco
    try {
        $df = Get-CimInstance -ClassName MSFT_PhysicalDisk -Namespace root\Microsoft\Windows\Storage | Select-Object -First 1
        $tipoDisco = switch ($df.MediaType) { 3{"HDD"} 4{"SSD"} 5{"SCM"} default{"N/D"} }
    } catch { $tipoDisco = "N/D" }

    # Usuario actual de Windows
    $usuarioWindows = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name

    $reporte = [PSCustomObject]@{
        # Datos del usuario
        Nombre_Usuario     = $nombreUsuario
        Cargo              = $cargo
        Area               = $area
        Ciudad_Sede        = $ciudad
        Estado_Equipo      = $estadoEquipo
        Observaciones      = $observaciones

        # Equipo
        Nombre_Equipo      = $env:COMPUTERNAME
        Usuario_Windows    = $usuarioWindows
        Fabricante         = $cs.Manufacturer.Trim()
        Modelo             = $cs.Model.Trim()
        Serial             = $bios.SerialNumber.Trim()

        # Hardware
        Procesador         = $cpu.Name.Trim()
        Nucleos_Logicos    = $cpu.NumberOfLogicalProcessors
        RAM_GB             = [math]::Round($cs.TotalPhysicalMemory / 1GB, 0)
        Disco_Total_GB     = [math]::Round($disco.Size / 1GB, 0)
        Disco_Libre_GB     = [math]::Round($disco.FreeSpace / 1GB, 0)
        Tipo_Disco         = $tipoDisco

        # Software
        Sistema_Operativo  = $so.Caption
        Version_SO         = $so.Version
        Arquitectura       = $so.OSArchitecture

        # Red
        IP                 = ($nic.IPAddress | Where-Object { $_ -match '^\d+\.\d+\.\d+\.\d+$' }) -join ", "
        MAC                = $nic.MACAddress

        # Fecha
        Fecha_Reporte      = Get-Date -Format "dd/MM/yyyy HH:mm"
        Ultimo_Inicio      = $so.LastBootUpTime.ToString("dd/MM/yyyy HH:mm")
    }

} catch {
    Write-Host "  ERROR al recopilar informacion: $_" -ForegroundColor Red
    Read-Host "  Presiona Enter para salir"
    exit
}

# ─── Guardar y enviar ─────────────────────────────────────────────────────────
$nombreArchivo = "Reporte_$($reporte.Nombre_Equipo)_$(Get-Date -Format 'yyyyMMdd_HHmm').csv"
$rutaTemporal  = "$env:TEMP\$nombreArchivo"

$reporte | Export-Csv -Path $rutaTemporal -NoTypeInformation -Encoding UTF8

$enviado = $false

# Opcion 1: Carpeta de red
if ($Config.CarpetaDestino -ne "" -and (Test-Path $Config.CarpetaDestino)) {
    try {
        Copy-Item -Path $rutaTemporal -Destination "$($Config.CarpetaDestino)\$nombreArchivo" -Force
        $enviado = $true
        Write-Host "  Guardado en carpeta de red correctamente." -ForegroundColor Green
    } catch {
        Write-Host "  No se pudo guardar en red: $_" -ForegroundColor Yellow
    }
}

# Opcion 2: Email
if (-not $enviado -and $Config.EmailDestino -ne "") {
    try {
        $credencial = New-Object System.Management.Automation.PSCredential(
            $Config.EmailUsuario,
            (ConvertTo-SecureString $Config.EmailPassword -AsPlainText -Force)
        )
        Send-MailMessage `
            -To $Config.EmailDestino `
            -From $Config.EmailUsuario `
            -Subject "Reporte equipo: $($reporte.Nombre_Equipo) - $nombreUsuario" `
            -Body "Adjunto el reporte del equipo solicitado por Soporte TI." `
            -Attachments $rutaTemporal `
            -SmtpServer $Config.EmailSMTP `
            -Port $Config.EmailPuerto `
            -UseSsl `
            -Credential $credencial
        $enviado = $true
        Write-Host "  Enviado por email correctamente." -ForegroundColor Green
    } catch {
        Write-Host "  No se pudo enviar por email: $_" -ForegroundColor Yellow
    }
}

# Opcion 3: Guardar localmente si no hay red/email
if (-not $enviado) {
    $rutaEscritorio = [System.IO.Path]::Combine([Environment]::GetFolderPath("Desktop"), $nombreArchivo)
    Copy-Item -Path $rutaTemporal -Destination $rutaEscritorio -Force
    Write-Host "  Guardado en tu escritorio: $nombreArchivo" -ForegroundColor Yellow
    Write-Host "  Por favor envialo a tu contacto de TI." -ForegroundColor Yellow
}

# ─── Resumen visual ───────────────────────────────────────────────────────────
Write-Host ""
Write-Host "  ╔══════════════════════════════════════════════╗" -ForegroundColor Green
Write-Host "  ║           REPORTE ENVIADO                    ║" -ForegroundColor Green
Write-Host "  ╚══════════════════════════════════════════════╝" -ForegroundColor Green
Write-Host ""
Write-Host "  Equipo   : $($reporte.Nombre_Equipo)" -ForegroundColor White
Write-Host "  Usuario  : $nombreUsuario ($cargo)" -ForegroundColor White
Write-Host "  Hardware : $($reporte.Fabricante) $($reporte.Modelo)" -ForegroundColor White
Write-Host "  RAM      : $($reporte.RAM_GB) GB   |   Disco: $($reporte.Disco_Total_GB) GB $tipoDisco" -ForegroundColor White
Write-Host "  S.O.     : $($reporte.Sistema_Operativo)" -ForegroundColor White
Write-Host ""
Write-Host "  Gracias! Puedes cerrar esta ventana." -ForegroundColor Gray
Write-Host ""
Start-Sleep -Seconds 5
