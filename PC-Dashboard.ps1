#Requires -Version 5.1

# ================================================================
# PC DASH v2.5.0
# Hardware & Diagnostics Dashboard
# Impulsado por Estero Software
#
# SOLO LECTURA
# No modifica BIOS, registro, servicios, drivers ni configuraciones.
# WinSAT formal y WinUtil se ejecutan aparte (ver README / menu final).
# ================================================================

param(
    [switch]$Quiet,
    [switch]$Json,
    [switch]$Export,
    [switch]$ExportHtml,
    [switch]$NoBaseline,
    [switch]$Full,
    [switch]$NoWinUtilPrompt
)

# ================================================================
# CONFIGURACION / ARGS
# ================================================================

$ErrorActionPreference = "SilentlyContinue"
$Script:Version = "2.5.0"
$Script:Brand = "Estero Software"
$Script:InstagramUrl = "https://instagram.com/estero.soft"
$Script:WebsiteUrl = "https://esterosoft.vercel.app/"
$Script:WinUtilUrl = "https://christitus.com/win"
$Script:WinUtilRepo = "https://github.com/ChrisTitusTech/winutil"
# Logo embebido (data URI) — Instagram CDN bloquea hotlink (CORP / NotSameOrigin)
$Script:LogoDataUri = "data:image/jpeg;base64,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"

$Script:Quiet = [bool]$Quiet
$Script:Json = [bool]$Json
$Script:ExportTxt = [bool]$Export
$Script:ExportHtml = [bool]$ExportHtml
$Script:SaveBaseline = -not $NoBaseline
$Script:Full = [bool]$Full
$Script:NoWinUtilPrompt = [bool]$NoWinUtilPrompt

# Compat: flags tambien desde $args (irm|iex / llamadas raras)
foreach ($Arg in $args) {
    switch -Regex ([string]$Arg) {
        '^--?(Quiet|quiet|q)$'              { $Script:Quiet = $true }
        '^--?(Json|json|j)$'                { $Script:Json = $true }
        '^--?(Export|export)$'              { $Script:ExportTxt = $true }
        '^--?(ExportHtml|html)$'            { $Script:ExportHtml = $true }
        '^--?(NoBaseline)$'                 { $Script:SaveBaseline = $false }
        '^--?(Full|full)$'                  { $Script:Full = $true }
        '^--?(NoWinUtilPrompt|nowinutil)$'  { $Script:NoWinUtilPrompt = $true }
    }
}

$Script:ConsoleUI = -not ($Script:Quiet -or $Script:Json)

if ($Script:ConsoleUI) {
    Clear-Host
    $Host.UI.RawUI.WindowTitle = "PC DASH v$($Script:Version) | Estero Software"
}

$Script:DataDir = Join-Path $env:LOCALAPPDATA "EsteroSoftware\PC-DASH"
$Script:BaselinePath = Join-Path $Script:DataDir "baseline.json"

if (-not (Test-Path $Script:DataDir)) {
    New-Item -ItemType Directory -Path $Script:DataDir -Force | Out-Null
}

# ================================================================
# FUNCIONES DE UI
# ================================================================

function Write-Line {
    param(
        [string]$Char = "-",
        [int]$Length = 64,
        [ConsoleColor]$Color = [ConsoleColor]::DarkGray
    )
    if (-not $Script:ConsoleUI) { return }
    Write-Host ("  " + ($Char * $Length)) -ForegroundColor $Color
}

function Write-Title {
    param([string]$Text)
    if (-not $Script:ConsoleUI) { return }
    Write-Host ""
    Write-Host "╔══════════════════════════════════════════════════════════════╗" -ForegroundColor Cyan
    Write-Host ("║  {0,-58}║" -f $Text) -ForegroundColor Cyan
    Write-Host "╚══════════════════════════════════════════════════════════════╝" -ForegroundColor Cyan
}

function Write-Section {
    param([string]$Icon, [string]$Text)
    if (-not $Script:ConsoleUI) { return }
    Write-Host ""
    Write-Host "  $Icon  $Text" -ForegroundColor Yellow
    Write-Line
}

function Write-Info {
    param(
        [string]$Name,
        [string]$Value,
        [ConsoleColor]$Color = [ConsoleColor]::White
    )
    if (-not $Script:ConsoleUI) { return }
    if ([string]::IsNullOrWhiteSpace([string]$Value)) { $Value = "N/D" }
    Write-Host ("  {0,-27}: " -f $Name) -NoNewline -ForegroundColor DarkGray
    Write-Host $Value -ForegroundColor $Color
}

function Write-Status {
    param(
        [string]$Name,
        [string]$Value,
        [ValidateSet("OK","WARN","BAD","INFO")]
        [string]$State = "INFO"
    )
    if (-not $Script:ConsoleUI) { return }

    switch ($State) {
        "OK"   { $Icon = "OK"; $Color = "Green" }
        "WARN" { $Icon = "!"; $Color = "Yellow" }
        "BAD"  { $Icon = "X"; $Color = "Red" }
        default { $Icon = "*"; $Color = "Gray" }
    }

    Write-Host "  [$Icon] " -NoNewline -ForegroundColor $Color
    Write-Host ("{0,-25}: " -f $Name) -NoNewline -ForegroundColor DarkGray
    Write-Host $Value -ForegroundColor $Color
}

function Write-Bar {
    param([string]$Label, [double]$Percent, [int]$Width = 28)
    if (-not $Script:ConsoleUI) { return }

    if ($Percent -lt 0) { $Percent = 0 }
    if ($Percent -gt 100) { $Percent = 100 }

    $Filled = [math]::Round(($Percent / 100) * $Width)
    $Empty = $Width - $Filled

    if ($Percent -lt 70) { $Color = "Green" }
    elseif ($Percent -lt 85) { $Color = "Yellow" }
    else { $Color = "Red" }

    $Bar = ("█" * $Filled) + ("░" * $Empty)
    Write-Host ("  {0,-27}: " -f $Label) -NoNewline -ForegroundColor DarkGray
    Write-Host "[$Bar] " -NoNewline -ForegroundColor $Color
    Write-Host ("{0,5:N1}%" -f $Percent) -ForegroundColor $Color
}

function Format-MHz {
    param([object]$MHz)
    if ($null -eq $MHz) { return "N/D" }
    return "$([math]::Round([double]$MHz, 0)) MHz"
}

function Safe-Value {
    param([object]$Value, [string]$Fallback = "N/D")
    if ($null -eq $Value) { return $Fallback }
    $String = [string]$Value
    if ([string]::IsNullOrWhiteSpace($String)) { return $Fallback }
    return $String
}

function Write-BrandInline {
    param(
        [string]$Before = "",
        [ConsoleColor]$BeforeColor = [ConsoleColor]::DarkGray,
        [string]$After = "",
        [ConsoleColor]$AfterColor = [ConsoleColor]::DarkGray
    )

    if ($Before) {
        Write-Host $Before -NoNewline -ForegroundColor $BeforeColor
    }

    # Colores del logo: Estero naranja, Software gris
    Write-Host "Estero" -NoNewline -ForegroundColor DarkYellow
    Write-Host " " -NoNewline
    Write-Host "Software" -NoNewline -ForegroundColor DarkGray

    if ($After) {
        Write-Host $After -ForegroundColor $AfterColor
    }
    else {
        Write-Host ""
    }
}

function Show-CollectProgress {
    param(
        [int]$Percent,
        [string]$Status
    )
    if (-not $Script:ConsoleUI) { return }

    if ($Percent -lt 0) { $Percent = 0 }
    if ($Percent -gt 100) { $Percent = 100 }

    Write-Progress -Activity "PC DASH — analizando equipo" -Status $Status -PercentComplete $Percent

    $Width = 28
    $Filled = [math]::Round(($Percent / 100.0) * $Width)
    $Empty = $Width - $Filled
    $Bar = ("█" * $Filled) + ("░" * $Empty)
    $Line = "  [{0}] {1,3}%  {2}" -f $Bar, $Percent, $Status
    if ($Line.Length -gt 78) { $Line = $Line.Substring(0, 78) }
    Write-Host ("`r" + $Line.PadRight(78)) -NoNewline -ForegroundColor Cyan
}

function Complete-CollectProgress {
    if (-not $Script:ConsoleUI) { return }
    Write-Progress -Activity "PC DASH — analizando equipo" -Completed
    Write-Host ("`r" + (" " * 78)) -NoNewline
    Write-Host "`r  [████████████████████████████] 100%  Listo                    " -ForegroundColor Green
    Write-Host ""
}

function Escape-Html {
    param([string]$Text)
    if ($null -eq $Text) { return "" }
    return [System.Net.WebUtility]::HtmlEncode([string]$Text)
}

function Get-DashRegValue {
    param(
        [string]$Path,
        [string]$Name
    )
    try {
        if (-not (Test-Path -LiteralPath $Path)) { return $null }
        $prop = Get-ItemProperty -LiteralPath $Path -Name $Name -ErrorAction SilentlyContinue
        if ($null -eq $prop) { return $null }
        return $prop.$Name
    }
    catch { return $null }
}

function Test-DashExpectedReg {
    param(
        [object]$Current,
        [string]$Expected,
        [switch]$HomeTelemetry
    )
    $exp = [string]$Expected
    if ($exp -eq " " -or [string]::IsNullOrWhiteSpace($exp)) {
        return ($null -eq $Current -or [string]$Current -eq "" -or [string]$Current -eq " ")
    }
    if ($null -eq $Current) { return $false }
    if ($HomeTelemetry) {
        $cur = [string]$Current
        if ($cur -eq "0" -or $cur -eq "1") { return $true }
    }
    return ([string]$Current -eq $exp)
}

function Get-DashServiceStartType {
    param([string]$Name)
    try {
        $svc = Get-Service -Name $Name -ErrorAction Stop
        return [string]$svc.StartType
    }
    catch { return $null }
}

function Get-WinUtilTweakCatalog {
    return @(
        @{
            Id = "WPFTweaksConsumerFeatures"; Name = "Consumer Features"; Presets = @("Minimal", "Standard"); Kind = "persistente"
            Registry = @(
                @{ Path = "HKLM:\SOFTWARE\Policies\Microsoft\Windows\CloudContent"; Name = "DisableWindowsConsumerFeatures"; Value = "1" }
            )
            Services = @()
        }
        @{
            Id = "WPFTweaksWPBT"; Name = "WPBT (software OEM al boot)"; Presets = @("Minimal", "Standard"); Kind = "persistente"
            Registry = @(
                @{ Path = "HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager"; Name = "DisableWpbtExecution"; Value = "1" }
            )
            Services = @()
        }
        @{
            Id = "WPFTweaksServices"; Name = "Servicios a Manual / Disabled"; Presets = @("Minimal", "Standard"); Kind = "persistente"
            Registry = @()
            Services = @(
                @{ Name = "CscService"; StartupType = "Disabled" }
                @{ Name = "DiagTrack"; StartupType = "Disabled" }
                @{ Name = "MapsBroker"; StartupType = "Manual" }
                @{ Name = "StorSvc"; StartupType = "Manual" }
                @{ Name = "SharedAccess"; StartupType = "Disabled" }
            )
        }
        @{
            Id = "WPFTweaksTelemetry"; Name = "Telemetria"; Presets = @("Minimal", "Standard"); Kind = "persistente"
            Registry = @(
                @{ Path = "HKCU:\Software\Microsoft\Windows\CurrentVersion\AdvertisingInfo"; Name = "Enabled"; Value = "0" }
                @{ Path = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Privacy"; Name = "TailoredExperiencesWithDiagnosticDataEnabled"; Value = "0" }
                @{ Path = "HKCU:\Software\Microsoft\Speech_OneCore\Settings\OnlineSpeechPrivacy"; Name = "HasAccepted"; Value = "0" }
                @{ Path = "HKCU:\Software\Microsoft\Input\TIPC"; Name = "Enabled"; Value = "0" }
                @{ Path = "HKCU:\Software\Microsoft\InputPersonalization"; Name = "RestrictImplicitInkCollection"; Value = "1" }
                @{ Path = "HKCU:\Software\Microsoft\InputPersonalization"; Name = "RestrictImplicitTextCollection"; Value = "1" }
                @{ Path = "HKCU:\Software\Microsoft\InputPersonalization\TrainedDataStore"; Name = "HarvestContacts"; Value = "0" }
                @{ Path = "HKCU:\Software\Microsoft\Personalization\Settings"; Name = "AcceptedPrivacyPolicy"; Value = "0" }
                @{ Path = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\DataCollection"; Name = "AllowTelemetry"; Value = "0"; HomeMin = $true }
                @{ Path = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced"; Name = "Start_TrackProgs"; Value = "0" }
                @{ Path = "HKLM:\SOFTWARE\Policies\Microsoft\Windows\System"; Name = "PublishUserActivities"; Value = "0" }
                @{ Path = "HKCU:\Software\Microsoft\Siuf\Rules"; Name = "NumberOfSIUFInPeriod"; Value = "0" }
                @{ Path = "HKCU:\Software\Microsoft\Siuf\Rules"; Name = "PeriodInNanoSeconds"; Value = " " }
            )
            Services = @(
                @{ Name = "DiagTrack"; StartupType = "Disabled" }
                @{ Name = "WerSvc"; StartupType = "Disabled" }
            )
        }
        @{
            Id = "WPFTweaksActivity"; Name = "Historial de actividad"; Presets = @("Standard"); Kind = "persistente"
            Registry = @(
                @{ Path = "HKLM:\SOFTWARE\Policies\Microsoft\Windows\System"; Name = "EnableActivityFeed"; Value = "1" }
                @{ Path = "HKLM:\SOFTWARE\Policies\Microsoft\Windows\System"; Name = "PublishUserActivities"; Value = "0" }
                @{ Path = "HKLM:\SOFTWARE\Policies\Microsoft\Windows\System"; Name = "UploadUserActivities"; Value = "0" }
            )
            Services = @()
        }
        @{
            Id = "WPFTweaksDisableExplorerAutoDiscovery"; Name = "Explorer sin auto-descubrimiento"; Presets = @("Standard"); Kind = "persistente"
            Registry = @(
                @{ Path = "HKCU:\Software\Classes\Local Settings\Software\Microsoft\Windows\Shell\Bags\AllFolders\Shell"; Name = "FolderType"; Value = "NotSpecified" }
            )
            Services = @()
        }
        @{
            Id = "WPFTweaksLocation"; Name = "Ubicacion"; Presets = @("Standard"); Kind = "persistente"
            Registry = @(
                @{ Path = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\CapabilityAccessManager\ConsentStore\location"; Name = "Value"; Value = "Deny" }
                @{ Path = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Sensor\Overrides\{BFA794E4-F964-4FDB-90F6-51056BFE4B44}"; Name = "SensorPermissionState"; Value = "0" }
                @{ Path = "HKLM:\SYSTEM\Maps"; Name = "AutoUpdateEnabled"; Value = "0" }
            )
            Services = @(
                @{ Name = "lfsvc"; StartupType = "Disabled" }
            )
        }
        @{
            Id = "WPFTweaksDeliveryOptimization"; Name = "Delivery Optimization"; Presets = @("Standard"); Kind = "persistente"
            Registry = @(
                @{ Path = "HKLM:\SOFTWARE\Policies\Microsoft\Windows\DeliveryOptimization"; Name = "DODownloadMode"; Value = "0" }
            )
            Services = @()
        }
        @{
            Id = "WPFTweaksEndTaskOnTaskbar"; Name = "Finalizar tarea en barra"; Presets = @("Standard"); Kind = "persistente"
            Registry = @(
                @{ Path = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced\TaskbarDeveloperSettings"; Name = "TaskbarEndTask"; Value = "1" }
            )
            Services = @()
        }
        @{
            Id = "WPFTweaksRestorePoint"; Name = "Frecuencia de punto de restauracion"; Presets = @("Standard"); Kind = "persistente"
            Registry = @(
                @{ Path = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\SystemRestore"; Name = "SystemRestorePointCreationFrequency"; Value = "0" }
            )
            Services = @()
        }
        @{
            Id = "WPFTweaksDiskCleanup"; Name = "Limpieza de disco"; Presets = @("Standard"); Kind = "puntual"
            Registry = @(); Services = @()
        }
        @{
            Id = "WPFTweaksDeleteTempFiles"; Name = "Borrar temporales"; Presets = @("Standard"); Kind = "puntual"
            Registry = @(); Services = @()
        }
    )
}

function Get-WinUtilTweakStatus {
    param(
        [hashtable]$Tweak,
        [switch]$IsHomeEdition
    )

    if ($Tweak.Kind -eq "puntual") {
        return [PSCustomObject]@{
            Id       = $Tweak.Id
            Name     = $Tweak.Name
            Presets  = @($Tweak.Presets)
            Kind     = "puntual"
            State    = "Puntual"
            Matched  = 0
            Total    = 0
            Detail   = "Accion de un solo uso; no deja un estado fijo para confirmar despues."
        }
    }

    $matched = 0
    $total = 0
    $misses = New-Object System.Collections.Generic.List[string]

    foreach ($reg in @($Tweak.Registry)) {
        $total++
        $current = Get-DashRegValue -Path $reg.Path -Name $reg.Name
        $homeTel = [bool]$reg.HomeMin -and $IsHomeEdition
        if (Test-DashExpectedReg -Current $current -Expected $reg.Value -HomeTelemetry:$homeTel) {
            $matched++
        }
        else {
            $misses.Add([string]$reg.Name) | Out-Null
        }
    }

    foreach ($svc in @($Tweak.Services)) {
        $start = Get-DashServiceStartType -Name $svc.Name
        if ($null -eq $start) { continue }
        $total++
        if ($start -eq $svc.StartupType) { $matched++ }
        else {
            $misses.Add("$($svc.Name)=$start") | Out-Null
        }
    }

    $state = "Pendiente"
    if ($total -gt 0 -and $matched -eq $total) { $state = "Aplicado" }
    elseif ($matched -gt 0) { $state = "Parcial" }

    $detail = "$matched / $total checks"
    if ($misses.Count -gt 0) {
        $detail = "$detail · falta: $($misses -join ', ')"
    }
    return [PSCustomObject]@{
        Id       = $Tweak.Id
        Name     = $Tweak.Name
        Presets  = @($Tweak.Presets)
        Kind     = "persistente"
        State    = $state
        Matched  = $matched
        Total    = $total
        Detail   = $detail
    }
}

function Get-WinUtilPresetCoverage {
    param(
        [object[]]$Results,
        [string]$Preset
    )
    $items = @($Results | Where-Object { $_.Kind -eq "persistente" -and ($_.Presets -contains $Preset) })
    $applied = @($items | Where-Object { $_.State -eq "Aplicado" }).Count
    $partial = @($items | Where-Object { $_.State -eq "Parcial" }).Count
    $pending = @($items | Where-Object { $_.State -eq "Pendiente" }).Count
    $complete = ($items.Count -gt 0 -and $applied -eq $items.Count)
    return [PSCustomObject]@{
        Preset   = $Preset
        Total    = $items.Count
        Applied  = $applied
        Partial  = $partial
        Pending  = $pending
        Complete = $complete
        Summary  = "$applied / $($items.Count) persistentes aplicados"
    }
}

function Invoke-ParallelCollect {
    param(
        [hashtable]$Tasks,
        [int]$Throttle = 6
    )

    $pool = [runspacefactory]::CreateRunspacePool(1, [Math]::Min($Throttle, $Tasks.Count))
    $pool.ApartmentState = "MTA"
    $pool.Open()
    $pipes = @()

    foreach ($name in $Tasks.Keys) {
        $ps = [powershell]::Create().AddScript($Tasks[$name])
        $ps.RunspacePool = $pool
        $pipes += [PSCustomObject]@{
            Name   = $name
            Pipe   = $ps
            Handle = $ps.BeginInvoke()
        }
    }

    $out = @{}
    foreach ($item in $pipes) {
        try {
            $out[$item.Name] = $item.Pipe.EndInvoke($item.Handle)
        }
        catch {
            $out[$item.Name] = $null
        }
        finally {
            $item.Pipe.Dispose()
        }
    }

    $pool.Close()
    $pool.Dispose()
    return $out
}

# ================================================================
# RECOLECCION DE DATOS (paralela)
# ================================================================

if ($Script:ConsoleUI) {
    Write-Host ""
    Write-Host "  Recolectando informacion del sistema..." -ForegroundColor DarkCyan
    Write-Host "  No cierres la ventana — esto puede tardar unos segundos." -ForegroundColor DarkGray
    if (-not $Script:Full) {
        Write-Host "  Modo rapido: BitLocker / inicio / LHM omitidos (usa -Full)." -ForegroundColor DarkGray
    }
    Write-Host ""
}

Show-CollectProgress 8 "Cargando informacion del equipo..."

$CollectTasks = [ordered]@{
    Core = {
        $ErrorActionPreference = "SilentlyContinue"
        [PSCustomObject]@{
            OS = Get-CimInstance Win32_OperatingSystem
            CPU = Get-CimInstance Win32_Processor
            Board = Get-CimInstance Win32_BaseBoard
            BIOS = Get-CimInstance Win32_BIOS
            ComputerSystem = Get-CimInstance Win32_ComputerSystem
            CSProduct = Get-CimInstance Win32_ComputerSystemProduct
        }
    }
    Storage = {
        $ErrorActionPreference = "SilentlyContinue"
        [PSCustomObject]@{
            RAM = @(Get-CimInstance Win32_PhysicalMemory)
            GPU = @(Get-CimInstance Win32_VideoController)
            Disks = @(Get-CimInstance Win32_DiskDrive)
            Volumes = @(Get-CimInstance Win32_LogicalDisk -Filter "DriveType=3")
            PhysicalDisks = @(Get-PhysicalDisk)
        }
    }
    Network = {
        $ErrorActionPreference = "SilentlyContinue"
        [PSCustomObject]@{
            Adapters = @(Get-NetAdapter | Sort-Object Status -Descending)
            NetIP = @(Get-NetIPAddress -AddressFamily IPv4 | Where-Object {
                $_.IPAddress -notlike "127.*" -and $_.PrefixOrigin -ne "WellKnown"
            })
            PowerPlan = (powercfg /getactivescheme) 2>$null
        }
    }
    Monitors = {
        $ErrorActionPreference = "SilentlyContinue"
        $names = @()
        try {
            foreach ($Mon in @(Get-CimInstance WmiMonitorID -Namespace root\wmi)) {
                $chars = @()
                if ($Mon.UserFriendlyName) {
                    foreach ($Code in $Mon.UserFriendlyName) {
                        if ($Code -ne 0) { $chars += [char]$Code }
                    }
                }
                $n = (-join $chars).Trim()
                if ([string]::IsNullOrWhiteSpace($n)) { $n = $null }
                $names += $n
            }
        }
        catch {}

        $screens = @()
        try {
            Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
            $screens = @([System.Windows.Forms.Screen]::AllScreens | Sort-Object { -not $_.Primary }, DeviceName)
        }
        catch {}

        $list = @()
        $count = [Math]::Max($screens.Count, $names.Count)
        if ($count -eq 0) { $count = 0 }

        for ($i = 0; $i -lt $count; $i++) {
            $name = if ($i -lt $names.Count -and $names[$i]) { $names[$i] } else { "Monitor #$($i + 1)" }
            $w = $null; $h = $null; $primary = $false; $res = "N/D"
            if ($i -lt $screens.Count) {
                $w = $screens[$i].Bounds.Width
                $h = $screens[$i].Bounds.Height
                $primary = [bool]$screens[$i].Primary
                $res = "{0} x {1}" -f $w, $h
                if (-not $names[$i] -and $screens[$i].DeviceName) {
                    $name = $screens[$i].DeviceName
                }
            }
            $list += [PSCustomObject]@{
                Name       = $name
                Width      = $w
                Height     = $h
                Resolution = $res
                Primary    = $primary
            }
        }

        [PSCustomObject]@{ Monitors = $list }
    }
    Security = {
        $ErrorActionPreference = "SilentlyContinue"
        $secureBoot = "N/D"
        try {
            if (Confirm-SecureBootUEFI) { $secureBoot = "ACTIVO" }
            else { $secureBoot = "DESACTIVADO" }
        }
        catch { $secureBoot = "N/D" }

        $tpmStatus = "N/D"
        $tpm = Get-Tpm
        if ($tpm) {
            if ($tpm.TpmPresent -and $tpm.TpmReady) { $tpmStatus = "ACTIVO / LISTO" }
            elseif ($tpm.TpmPresent) { $tpmStatus = "DETECTADO / NO LISTO" }
            else { $tpmStatus = "NO DETECTADO" }
        }

        $defenderStatus = "N/D"
        try {
            $def = Get-MpComputerStatus
            if ($def.RealTimeProtectionEnabled) { $defenderStatus = "PROTECCION EN TIEMPO REAL: ON" }
            else { $defenderStatus = "PROTECCION EN TIEMPO REAL: OFF" }
        }
        catch { $defenderStatus = "N/D" }

        $firewallStatus = "N/D"
        try {
            $profiles = Get-NetFirewallProfile
            if (($profiles | Where-Object Enabled -eq $false).Count -eq 0) { $firewallStatus = "ACTIVO" }
            else { $firewallStatus = "ALGUN PERFIL DESACTIVADO" }
        }
        catch { $firewallStatus = "N/D" }

        $reboot = "N/D"
        try {
            $pending = Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending"
            $reboot = if ($pending) { "SI" } else { "NO" }
        }
        catch { $reboot = "N/D" }

        [PSCustomObject]@{
            SecureBoot = $secureBoot
            TPMStatus = $tpmStatus
            DefenderStatus = $defenderStatus
            FirewallStatus = $firewallStatus
            RebootRequired = $reboot
        }
    }
    License = {
        $ErrorActionPreference = "SilentlyContinue"
        $activation = "N/D"
        try {
            $lic = Get-CimInstance SoftwareLicensingProduct |
                Where-Object { $_.PartialProductKey -and $_.Name -match "Windows" } |
                Select-Object -First 1
            if ($lic) {
                switch ($lic.LicenseStatus) {
                    0 { $activation = "Sin licencia" }
                    1 { $activation = "ACTIVADO" }
                    2 { $activation = "En periodo de gracia" }
                    3 { $activation = "Fuera de periodo de gracia" }
                    4 { $activation = "Notificacion pendiente" }
                    5 { $activation = "Modo notificacion" }
                    default { $activation = "Estado $($lic.LicenseStatus)" }
                }
            }
        }
        catch {}
        [PSCustomObject]@{ WindowsActivation = $activation }
    }
    Processes = {
        $ErrorActionPreference = "SilentlyContinue"
        $procs = @(Get-Process | Where-Object { $_.Name -ne "Idle" -and $_.Id -ne 0 })
        $topCpu = @(
            $procs | Sort-Object CPU -Descending | Select-Object -First 5 | ForEach-Object {
                [PSCustomObject]@{
                    Name = $_.ProcessName
                    PID  = $_.Id
                    CPU  = [math]::Round([double]$_.CPU, 1)
                    RAM  = [math]::Round($_.WorkingSet64 / 1MB, 1)
                }
            }
        )
        $topRam = @(
            $procs | Sort-Object WorkingSet64 -Descending | Select-Object -First 5 | ForEach-Object {
                [PSCustomObject]@{
                    Name = $_.ProcessName
                    PID  = $_.Id
                    CPU  = [math]::Round([double]$_.CPU, 1)
                    RAM  = [math]::Round($_.WorkingSet64 / 1MB, 1)
                }
            }
        )
        [PSCustomObject]@{ TopCPU = $topCpu; TopRAM = $topRam }
    }
    Temp = {
        $ErrorActionPreference = "SilentlyContinue"
        $cpuTemp = "N/D"
        $cpuTempNum = $null
        $gpuTemp = "N/D"
        $tempSource = "N/D"

        # ACPI rapido por defecto; LHM solo si Full se pasa por argumento externo
        $useLhm = $false
        try {
            $ThermalZones = @(Get-CimInstance -Namespace "root/wmi" -ClassName MSAcpi_ThermalZoneTemperature)
            $Temps = @()
            foreach ($Zone in $ThermalZones) {
                if ($Zone.CurrentTemperature -and $Zone.CurrentTemperature -gt 0) {
                    $Celsius = [math]::Round(($Zone.CurrentTemperature / 10) - 273.15, 1)
                    if ($Celsius -gt 0 -and $Celsius -lt 120) { $Temps += $Celsius }
                }
            }
            if ($Temps.Count -gt 0) {
                $cpuTempNum = [math]::Round(($Temps | Measure-Object -Average).Average, 1)
                $cpuTemp = "$cpuTempNum °C"
                $tempSource = "WMI ACPI (aproximado)"
            }
        }
        catch {}

        [PSCustomObject]@{
            CPUTemp = $cpuTemp
            CPUTempNum = $cpuTempNum
            GPUTemp = $gpuTemp
            TempSource = $tempSource
            UseLhmPlaceholder = $useLhm
        }
    }
    WinSAT = {
        $ErrorActionPreference = "SilentlyContinue"
        $ws = $null
        try { $ws = Get-CimInstance Win32_WinSAT } catch { $ws = $null }

        $cpuS = $null; $memS = $null; $gfxS = $null; $d3dS = $null; $diskS = $null; $spr = $null
        if ($ws) {
            try { $cpuS = [double]$ws.CPUScore } catch {}
            try { $memS = [double]$ws.MemoryScore } catch {}
            try { $gfxS = [double]$ws.GraphicsScore } catch {}
            try { $d3dS = [double]$ws.D3DScore } catch {}
            try { $diskS = [double]$ws.DiskScore } catch {}
            try { $spr = [double]$ws.WinSPRLevel } catch {}
        }

        $has = ($null -ne $spr -and $spr -gt 0)

        [PSCustomObject]@{
            Assessed       = $has
            WinSPRLevel    = $spr
            CPUScore       = $cpuS
            MemoryScore    = $memS
            GraphicsScore  = $gfxS
            D3DScore       = $d3dS
            DiskScore      = $diskS
        }
    }
}

$Parallel = Invoke-ParallelCollect -Tasks $CollectTasks -Throttle 8
Show-CollectProgress 55 "Casi listo, organizando datos..."

$Core = $Parallel["Core"] | Select-Object -First 1
$Storage = $Parallel["Storage"] | Select-Object -First 1
$Network = $Parallel["Network"] | Select-Object -First 1
$MonPack = $Parallel["Monitors"] | Select-Object -First 1
$Sec = $Parallel["Security"] | Select-Object -First 1
$Lic = $Parallel["License"] | Select-Object -First 1
$ProcPack = $Parallel["Processes"] | Select-Object -First 1
$TempPack = $Parallel["Temp"] | Select-Object -First 1
$WinSATPack = $Parallel["WinSAT"] | Select-Object -First 1

$OS = $Core.OS
$CPU = $Core.CPU
$Board = $Core.Board
$BIOS = $Core.BIOS
$ComputerSystem = $Core.ComputerSystem
$CSProduct = $Core.CSProduct

$RAM = @($Storage.RAM)
$GPU = @($Storage.GPU)
$Disks = @($Storage.Disks)
$Volumes = @($Storage.Volumes)
$PhysicalDisks = @($Storage.PhysicalDisks)

$Adapters = @($Network.Adapters)
$NetIP = @($Network.NetIP)
$PowerPlan = $Network.PowerPlan

$MonitorInfo = @($MonPack.Monitors)
$Monitors = $MonitorInfo  # compat nombre

$SecureBoot = $Sec.SecureBoot
$TPMStatus = $Sec.TPMStatus
$DefenderStatus = $Sec.DefenderStatus
$FirewallStatus = $Sec.FirewallStatus
$RebootRequired = $Sec.RebootRequired

$WindowsActivation = $Lic.WindowsActivation
$TopCPU = @($ProcPack.TopCPU)
$TopRAM = @($ProcPack.TopRAM)

$CPUTemp = $TempPack.CPUTemp
$CPUTempNum = $TempPack.CPUTempNum
$GPUTemp = $TempPack.GPUTemp
$TempSource = $TempPack.TempSource

$WinSATAssessed = [bool]$WinSATPack.Assessed
$WinSATSPR = $WinSATPack.WinSPRLevel
$WinSATCPU = $WinSATPack.CPUScore
$WinSATMem = $WinSATPack.MemoryScore
$WinSATGfx = $WinSATPack.GraphicsScore
$WinSATD3D = $WinSATPack.D3DScore
$WinSATDisk = $WinSATPack.DiskScore

function Format-WinSATScore {
    param([object]$Value)
    if ($null -eq $Value -or [double]$Value -le 0) { return "N/D" }
    return ("{0:N1}" -f [double]$Value)
}

# Opcionales lentos (-Full)
$StartupApps = @()
$BitLockerStatus = "Omitido (usa -Full)"

if ($Script:Full) {
    Show-CollectProgress 70 "Cargando detalles extra..."

    try { $StartupApps = @(Get-CimInstance Win32_StartupCommand) } catch { $StartupApps = @() }

    try {
        $BitLocker = Get-BitLockerVolume -MountPoint "C:" -ErrorAction SilentlyContinue
        if ($BitLocker) { $BitLockerStatus = [string]$BitLocker.ProtectionStatus }
        else { $BitLockerStatus = "N/D" }
    }
    catch { $BitLockerStatus = "N/D (requiere admin)" }

    try {
        $LHMSensors = @(Get-CimInstance -Namespace "root/LibreHardwareMonitor" -ClassName Sensor)
        if ($LHMSensors.Count -gt 0) {
            $CpuTemps = @(
                $LHMSensors | Where-Object {
                    $_.SensorType -eq "Temperature" -and
                    ($_.Name -match "CPU|Core|Tctl|Tdie|Package" -or $_.Parent -match "CPU|AMD|Ryzen|Intel")
                } | ForEach-Object {
                    try { [double]$_.Value } catch { $null }
                } | Where-Object { $_ -ne $null -and $_ -gt 0 -and $_ -lt 120 }
            )
            if ($CpuTemps.Count -gt 0) {
                $CPUTempNum = [math]::Round(($CpuTemps | Measure-Object -Average).Average, 1)
                $CPUTemp = "$CPUTempNum °C"
                $TempSource = "LibreHardwareMonitor"
            }
            $GpuTemps = @(
                $LHMSensors | Where-Object {
                    $_.SensorType -eq "Temperature" -and
                    ($_.Name -match "GPU" -or $_.Parent -match "GPU|Radeon|NVIDIA|GeForce")
                } | ForEach-Object {
                    try { [double]$_.Value } catch { $null }
                } | Where-Object { $_ -ne $null -and $_ -gt 0 -and $_ -lt 120 }
            )
            if ($GpuTemps.Count -gt 0) {
                $GPUTemp = "$([math]::Round(($GpuTemps | Measure-Object -Average).Average, 1)) °C"
            }
        }
    }
    catch {}
}

Show-CollectProgress 82 "Preparando el informe..."

# ================================================================
# CPU / RAM
# ================================================================

$CPUName = Safe-Value ($CPU.Name -replace "\s+", " ")
$RAMTotalBytes = ($RAM | Measure-Object Capacity -Sum).Sum
$RAMTotalGB = [math]::Round(([double]$RAMTotalBytes / 1GB), 0)
$RAMSPD = ($RAM | Select-Object -First 1).Speed
$RAMConfigured = ($RAM | Select-Object -First 1).ConfiguredClockSpeed

$RAMUsedPercent = 0
$RAMUsedGB = 0
$RAMFreeGB = 0

if ($OS.TotalVisibleMemorySize -gt 0) {
    $TotalKB = [double]$OS.TotalVisibleMemorySize
    $FreeKB = [double]$OS.FreePhysicalMemory
    $UsedKB = $TotalKB - $FreeKB
    $RAMUsedPercent = [math]::Round(($UsedKB / $TotalKB) * 100, 1)
    $RAMUsedGB = [math]::Round($UsedKB / 1MB, 1)
    $RAMFreeGB = [math]::Round($FreeKB / 1MB, 1)
}

$CPULoad = Safe-Value $CPU.LoadPercentage "0"
$CPULoadNum = 0
[void][double]::TryParse([string]$CPULoad, [ref]$CPULoadNum)

$CPUClockCurrent = [double]$CPU.CurrentClockSpeed
$CPUClockMax = [double]$CPU.MaxClockSpeed

# ================================================================
# BIOS DATE
# ================================================================

$BIOSDate = "N/D"
try {
    if ($BIOS.ReleaseDate -is [DateTime]) {
        $BIOSDate = $BIOS.ReleaseDate.ToString("dd/MM/yyyy")
    }
    else {
        $BIOSDate = [Management.ManagementDateTimeConverter]::ToDateTime($BIOS.ReleaseDate).ToString("dd/MM/yyyy")
    }
}
catch { $BIOSDate = "N/D" }

# ================================================================
# CPU BOOST ESTIMADO
# ================================================================

$CPUBoost = "N/D"
if ($CPUName -match "9600X") { $CPUBoost = "Hasta 5.4 GHz" }
elseif ($CPUName -match "9700X") { $CPUBoost = "Hasta 5.5 GHz" }
elseif ($CPUName -match "9800X3D") { $CPUBoost = "Hasta 5.2 GHz" }
elseif ($CPUName -match "Ryzen") { $CPUBoost = "Consultar especificaciones AMD" }

# ================================================================
# RAM VOLTAJE / CANALES
# ================================================================

$RAMVoltage = "N/D"
$VoltageRaw = ($RAM | Select-Object -First 1).ConfiguredVoltage
if ($VoltageRaw -and $VoltageRaw -gt 0) {
    $RAMVoltage = "$([math]::Round($VoltageRaw / 1000, 3)) V"
}
$RAMChannels = @($RAM | Select-Object -ExpandProperty BankLabel -Unique).Count

# ================================================================
# VIRTUALIZACION / ENERGIA
# ================================================================

$Virtualization = "N/D"
try {
    if ($ComputerSystem.HypervisorPresent) { $Virtualization = "Hypervisor activo" }
    elseif ($CPU.VirtualizationFirmwareEnabled) { $Virtualization = "Habilitada en firmware" }
    else { $Virtualization = "No detectada / deshabilitada" }
}
catch {}

$PowerPlanName = "N/D"
if ($PowerPlan -match "\((.+?)\)") { $PowerPlanName = $Matches[1] }

# ================================================================
# UPTIME
# ================================================================

$Uptime = "N/D"
$BootTimeFormatted = "N/D"
try {
    $BootTime = $OS.LastBootUpTime
    $UptimeSpan = (Get-Date) - $BootTime
    $Uptime = "{0}d {1}h {2}m" -f $UptimeSpan.Days, $UptimeSpan.Hours, $UptimeSpan.Minutes
    $BootTimeFormatted = $BootTime.ToString("dd/MM/yyyy HH:mm")
}
catch {}

# ================================================================
# SCORE
# ================================================================

Show-CollectProgress 90 "Calculando salud del sistema..."
$Score = 100
$ScoreDeductions = @()

function Add-ScoreHit {
    param(
        [int]$Points,
        [string]$Why,
        [string]$Fix
    )
    $script:Score -= $Points
    $script:ScoreDeductions += [PSCustomObject]@{
        Points = $Points
        Why    = $Why
        Fix    = $Fix
    }
}

if ($RAMConfigured -lt 5600) {
    Add-ScoreHit 10 "RAM bajo perfil esperado (DDR5-$RAMConfigured)" "Activa EXPO/XMP en BIOS para la velocidad de kit (ej. 6000 MT/s)."
}
if ($RAM.Count -ne 2 -and $RAM.Count -ne 4) {
    Add-ScoreHit 5 "Configuracion RAM atipica ($($RAM.Count) modulo(s))" "Usa 2 o 4 modulos iguales en dual/quad channel."
}

$CDrive = $Volumes | Where-Object { $_.DeviceID -eq "C:" }
if ($CDrive) {
    $FreePercentC = ($CDrive.FreeSpace / $CDrive.Size) * 100
    if ($FreePercentC -lt 10) {
        Add-ScoreHit 25 "Poco espacio en C: ($([math]::Round($FreePercentC,0))% libre)" "Libera espacio o amplia el disco; deja al menos 20% libre."
    }
    elseif ($FreePercentC -lt 20) {
        Add-ScoreHit 10 "Espacio C: bajo ($([math]::Round($FreePercentC,0))% libre)" "Libera archivos/apps hasta dejar ~20% libre en C:."
    }
}

$Ethernet = $Adapters |
    Where-Object {
        $_.Status -eq "Up" -and
        $_.InterfaceDescription -match "Ethernet|Realtek|Intel|2\.5Gb|LAN|Killer"
    } |
    Select-Object -First 1

if ($SecureBoot -eq "DESACTIVADO") {
    Add-ScoreHit 5 "Secure Boot desactivado" "Activa Secure Boot en BIOS/UEFI (Boot > Secure Boot)."
}
if ($TPMStatus -eq "NO DETECTADO") {
    Add-ScoreHit 8 "TPM no detectado" "En BIOS ASRock: Advanced > CPU Configuration > AMD fTPM Switch = AMD CPU fTPM. Guarda y reinicia."
}
elseif ($TPMStatus -match "NO LISTO") {
    Add-ScoreHit 5 "TPM detectado pero no listo" "Abre 'Seguridad de Windows' > Seguridad del dispositivo y completa la configuracion TPM."
}
if ($DefenderStatus -match "OFF") {
    Add-ScoreHit 15 "Microsoft Defender desactivado" "Activa la proteccion en tiempo real en Seguridad de Windows."
}
if ($FirewallStatus -ne "ACTIVO" -and $FirewallStatus -ne "N/D") {
    Add-ScoreHit 10 "Firewall incompleto" "Activa el Firewall de Windows en todos los perfiles (dominio/privada/publica)."
}
if ($RebootRequired -eq "SI") {
    Add-ScoreHit 5 "Reinicio pendiente de Windows" "Reinicia el PC para terminar actualizaciones pendientes."
}
if ($CPULoadNum -gt 90) {
    Add-ScoreHit 5 "CPU muy cargada ($CPULoadNum%)" "Cierra procesos pesados y vuelve a medir en reposo."
}
if ($RAMUsedPercent -gt 90) {
    Add-ScoreHit 8 "RAM casi llena ($RAMUsedPercent%)" "Cierra apps con mucha memoria o amplia RAM."
}

if ($null -ne $CPUTempNum -and $CPUTempNum -ge 90) {
    Add-ScoreHit 15 "Temperatura CPU elevada ($CPUTemp)" "Revisa cooler, pasta termica y flujo de aire del gabinete."
}
elseif ($null -ne $CPUTempNum -and $CPUTempNum -ge 80) {
    Add-ScoreHit 8 "Temperatura CPU alta ($CPUTemp)" "Mejora refrigeracion o baja el consumo en reposo/carga."
}

foreach ($PD in $PhysicalDisks) {
    if ($PD.HealthStatus -and $PD.HealthStatus -ne "Healthy") {
        Add-ScoreHit 20 "Disco $($PD.FriendlyName): $($PD.HealthStatus)" "Respalda datos y diagnostica/reemplaza el disco."
    }
}

$ScoreNotes = @($ScoreDeductions | ForEach-Object { "-$($_.Points) pts · $($_.Why)" })

if ($Score -lt 0) { $Score = 0 }

if ($Score -ge 90) { $ScoreLabel = "EXCELENTE"; $ScoreColor = "Green" }
elseif ($Score -ge 75) { $ScoreLabel = "BUENO"; $ScoreColor = "Green" }
elseif ($Score -ge 60) { $ScoreLabel = "ACEPTABLE"; $ScoreColor = "Yellow" }
else { $ScoreLabel = "REQUIERE ATENCION"; $ScoreColor = "Red" }

# ================================================================
# RECOMENDACIONES WINUTIL (puente ligero — no aplica cambios)
# ================================================================

$WinUtilRecs = New-Object System.Collections.Generic.List[string]

if ($Score -ge 90) {
    $WinUtilPreset = "Minimal"
    $WinUtilPresetWhy = "El equipo ya esta sano; conviene un perfil suave si queres tocar algo."
}
elseif ($Score -ge 60) {
    $WinUtilPreset = "Standard"
    $WinUtilPresetWhy = "Balance razonable para la mayoria de PCs con pendientes de soft/Windows."
}
else {
    $WinUtilPreset = "Standard"
    $WinUtilPresetWhy = "Hay varios pendientes; Standard primero. Evita Advanced a ciegas."
}

$WinUtilRecs.Add("Preset sugerido: $WinUtilPreset — $WinUtilPresetWhy") | Out-Null
$WinUtilRecs.Add("PC DASH solo diagnostica. WinUtil (Chris Titus) aplica tweaks y requiere Administrador.") | Out-Null
$WinUtilRecs.Add("Antes de tweaks: crear punto de restauracion. No uses Advanced ni 'optimizar todo' a ciegas.") | Out-Null

# Pasos cortos para aplicar el preset en WinUtil (GUI)
$WinUtilSteps = @(
    "1) Abrí PowerShell como Administrador y corre:  irm $($Script:WinUtilUrl) | iex"
    "2) En WinUtil anda a la pestana Tweaks."
    "3) Arriba toca el boton  $WinUtilPreset  (selecciona ese preset)."
    "4) Creá / confirma punto de restauracion (si no aparece, crealo en Windows antes)."
    "5) Abajo toca  Run Tweaks  y espera a que termine."
    "6) Si pide reinicio, reinicia. Luego volvé a correr PC DASH para verificar."
)
$WinUtilAutoCmd = "& ([ScriptBlock]::Create((irm $($Script:WinUtilUrl)))) -Preset $WinUtilPreset"

foreach ($Hit in $ScoreDeductions) {
    if ($Hit.Why -match "espacio|Poco espacio|Espacio C") {
        $WinUtilRecs.Add("Disco: liberar espacio en C: (Storage Sense / limpiar apps). WinUtil no reemplaza ampliar disco.") | Out-Null
    }
    elseif ($Hit.Why -match "Reinicio pendiente") {
        $WinUtilRecs.Add("Windows: reinicia antes de aplicar tweaks para cerrar updates pendientes.") | Out-Null
    }
    elseif ($Hit.Why -match "RAM casi|CPU muy cargada") {
        $WinUtilRecs.Add("Rendimiento: revisar procesos en segundo plano y programas de inicio (WinUtil > Config).") | Out-Null
    }
    elseif ($Hit.Why -match "Defender|Firewall") {
        $WinUtilRecs.Add("Seguridad: reactiva Defender/Firewall en Windows. No desactives protecciones con presets agresivos.") | Out-Null
    }
    elseif ($Hit.Why -match "Temperatura|RAM bajo perfil|TPM|Secure Boot") {
        $WinUtilRecs.Add("Hardware/BIOS: '$($Hit.Why)' — esto no lo arregla WinUtil; sigue el fix del score.") | Out-Null
    }
}

if ($Script:Full -and $StartupApps.Count -ge 12) {
    $WinUtilRecs.Add("Inicio: $($StartupApps.Count) entradas detectadas — conviene depurar startup en WinUtil / Administrador de tareas.") | Out-Null
}

if (-not $WinSATAssessed) {
    $WinUtilRecs.Add("WinSAT: no hay assessment previo. Para medirlo aparte (admin): winsat formal  →  luego Get-CimInstance Win32_WinSAT") | Out-Null
}
elseif ($null -ne $WinSATDisk -and [double]$WinSATDisk -gt 0 -and [double]$WinSATDisk -lt 6.5) {
    $WinUtilRecs.Add("WinSAT disco bajo ($(Format-WinSATScore $WinSATDisk)): revisar salud SSD/HDD y espacio libre; no es un 'tweak' de WinUtil.") | Out-Null
}

$WinUtilRecs = @($WinUtilRecs | Select-Object -Unique)

# ================================================================
# DETECCION DE TWEAKS YA APLICADOS (solo lectura)
# ================================================================

Show-CollectProgress 92 "Revisando tweaks de WinUtil ya aplicados..."
$IsHomeEdition = [string]$OS.Caption -match "Home|Core"
$WinUtilTweakResults = @(
    foreach ($TweakDef in @(Get-WinUtilTweakCatalog)) {
        Get-WinUtilTweakStatus -Tweak $TweakDef -IsHomeEdition:$IsHomeEdition
    }
)
$WinUtilMinimalCoverage = Get-WinUtilPresetCoverage -Results $WinUtilTweakResults -Preset "Minimal"
$WinUtilStandardCoverage = Get-WinUtilPresetCoverage -Results $WinUtilTweakResults -Preset "Standard"
$WinUtilSuggestedCoverage = if ($WinUtilPreset -eq "Minimal") { $WinUtilMinimalCoverage } else { $WinUtilStandardCoverage }
$WinUtilPresetAlreadyApplied = [bool]$WinUtilSuggestedCoverage.Complete

if ($WinUtilPresetAlreadyApplied) {
    $WinUtilPresetWhy = "El preset $WinUtilPreset ya se detecta aplicado en este equipo."
}
elseif ($WinUtilSuggestedCoverage.Applied -gt 0 -or $WinUtilSuggestedCoverage.Partial -gt 0) {
    $WinUtilPresetWhy = "$($WinUtilSuggestedCoverage.Summary). Faltan tweaks del preset $WinUtilPreset."
}

$WinUtilDetectNote = if ($WinUtilMinimalCoverage.Complete -and $WinUtilStandardCoverage.Complete) {
    "Minimal y Standard ya estan aplicados (tweaks persistentes)."
}
elseif ($WinUtilStandardCoverage.Complete) {
    "Standard ya esta aplicado (tweaks persistentes)."
}
elseif ($WinUtilMinimalCoverage.Complete) {
    "Minimal ya esta aplicado. Standard: $($WinUtilStandardCoverage.Summary)."
}
else {
    "Minimal: $($WinUtilMinimalCoverage.Summary). Standard: $($WinUtilStandardCoverage.Summary)."
}

$WinUtilRecs = @($WinUtilRecs | Where-Object { $_ -notmatch "^Preset sugerido:" })
$WinUtilRecs = @(
    "Preset sugerido: $WinUtilPreset — $WinUtilPresetWhy"
    "Estado detectado: $WinUtilDetectNote"
) + @($WinUtilRecs)

if ($WinUtilPresetAlreadyApplied) {
    $WinUtilRecs += "No hace falta volver a correr $WinUtilPreset. El scan lee registro y servicios; no modifica nada."
}

$WinUtilRecs = @($WinUtilRecs | Select-Object -Unique)

# ================================================================
# BASELINE (comparar con ultimo scan)
# ================================================================

Show-CollectProgress 95 "Comparando con el ultimo analisis..."
$BaselineDiffs = @()
$PreviousBaseline = $null

if (Test-Path $Script:BaselinePath) {
    try {
        $PreviousBaseline = Get-Content -Path $Script:BaselinePath -Raw -Encoding UTF8 | ConvertFrom-Json
    }
    catch { $PreviousBaseline = $null }
}

$CurrentSnapshot = [ordered]@{
    Timestamp     = (Get-Date).ToString("o")
    Computer      = $env:COMPUTERNAME
    Score         = $Score
    CPUName       = $CPUName
    CPUClockMHz   = $CPUClockCurrent
    CPULoad       = $CPULoadNum
    CPUTemp       = $CPUTempNum
    RAMGB         = $RAMTotalGB
    RAMConfigured = [int]$RAMConfigured
    RAMUsedPct    = $RAMUsedPercent
    GPUName       = $(if ($GPU.Count) { $GPU[0].Name } else { $null })
    DiskCount     = $Disks.Count
}

if ($PreviousBaseline) {
    $PrevClock = [double]$PreviousBaseline.CPUClockMHz
    $PrevRAMCfg = [double]$PreviousBaseline.RAMConfigured
    $PrevScore = [double]$PreviousBaseline.Score
    $PrevTemp = $PreviousBaseline.CPUTemp

    if ($PrevRAMCfg -gt 0 -and $RAMConfigured -gt 0 -and ($PrevRAMCfg - $RAMConfigured) -ge 200) {
        $BaselineDiffs += "RAM bajo vs baseline: $PrevRAMCfg -> $RAMConfigured MT/s"
    }

    if ($PrevClock -gt 0 -and $CPUClockCurrent -gt 0 -and ($PrevClock - $CPUClockCurrent) -ge 300) {
        $BaselineDiffs += "Clock CPU bajo vs baseline: $PrevClock -> $CPUClockCurrent MHz"
    }

    if ($PrevScore -gt 0 -and ($PrevScore - $Score) -ge 10) {
        $BaselineDiffs += "Score bajo vs baseline: $PrevScore -> $Score"
    }

    if ($null -ne $PrevTemp -and $null -ne $CPUTempNum -and ($CPUTempNum - $PrevTemp) -ge 10) {
        $BaselineDiffs += "Temp CPU subio vs baseline: $PrevTemp -> $CPUTempNum °C"
    }

    if ($PreviousBaseline.RAMGB -and $RAMTotalGB -lt [int]$PreviousBaseline.RAMGB) {
        $BaselineDiffs += "RAM total menor vs baseline: $($PreviousBaseline.RAMGB) -> $RAMTotalGB GB"
    }
}

if ($Script:SaveBaseline) {
    try {
        ($CurrentSnapshot | ConvertTo-Json -Depth 4) | Set-Content -Path $Script:BaselinePath -Encoding UTF8
    }
    catch {}
}

$ScanDate = Get-Date -Format "dd/MM/yyyy HH:mm:ss"

# Carpeta desde donde se ejecuta el comando (cwd)
$ExportDir = (Get-Location).Path
if ([string]::IsNullOrWhiteSpace($ExportDir) -or -not (Test-Path $ExportDir)) {
    $ExportDir = [Environment]::GetFolderPath("Desktop")
}

# ================================================================
# OBJETO JSON / INFORME
# ================================================================

$ReportObject = [ordered]@{
    product       = "PC DASH"
    version       = $Script:Version
    brand         = $Script:Brand
    instagram     = $Script:InstagramUrl
    timestamp     = $ScanDate
    computer      = $env:COMPUTERNAME
    user          = "$env:USERDOMAIN\$env:USERNAME"
    score         = $Score
    scoreLabel    = $ScoreLabel
    scoreNotes    = @($ScoreNotes)
    baselineDiffs = @($BaselineDiffs)
    winsat = [ordered]@{
        assessed      = $WinSATAssessed
        winSPRLevel   = $WinSATSPR
        cpuScore      = $WinSATCPU
        memoryScore   = $WinSATMem
        graphicsScore = $WinSATGfx
        d3dScore      = $WinSATD3D
        diskScore     = $WinSATDisk
        note          = "Solo lectura del ultimo assessment. Para regenerar: winsat formal (admin, aparte)."
    }
    winutil = [ordered]@{
        suggestedPreset = $WinUtilPreset
        suggestedAlreadyApplied = $WinUtilPresetAlreadyApplied
        detected        = [ordered]@{
            note     = $WinUtilDetectNote
            minimal  = $WinUtilMinimalCoverage
            standard = $WinUtilStandardCoverage
            tweaks   = @($WinUtilTweakResults | ForEach-Object {
                [ordered]@{
                    id      = $_.Id
                    name    = $_.Name
                    presets = @($_.Presets)
                    kind    = $_.Kind
                    state   = $_.State
                    matched = $_.Matched
                    total   = $_.Total
                    detail  = $_.Detail
                }
            })
        }
        recommendations = @($WinUtilRecs)
        steps           = @($WinUtilSteps)
        autoCommand     = $WinUtilAutoCmd
        launchUrl       = $Script:WinUtilUrl
        repoUrl         = $Script:WinUtilRepo
        note            = "Puente ligero: PC DASH no aplica tweaks. El scan detecta tweaks ya aplicados."
    }
    windows = [ordered]@{
        caption = $OS.Caption
        version = $OS.Version
        build = $OS.BuildNumber
        arch = $OS.OSArchitecture
        activation = $WindowsActivation
        uptime = $Uptime
        powerPlan = $PowerPlanName
        virtualization = $Virtualization
    }
    cpu = [ordered]@{
        name = $CPUName
        cores = $CPU.NumberOfCores
        threads = $CPU.NumberOfLogicalProcessors
        load = $CPULoadNum
        clockMHz = $CPUClockCurrent
        maxClockMHz = $CPUClockMax
        boost = $CPUBoost
        temp = $CPUTemp
        tempSource = $TempSource
        socket = $CPU.SocketDesignation
    }
    ram = [ordered]@{
        totalGB = $RAMTotalGB
        usedPercent = $RAMUsedPercent
        modules = $RAM.Count
        spd = $RAMSPD
        configured = $RAMConfigured
        voltage = $RAMVoltage
    }
    gpu = @(
        $GPU | ForEach-Object {
            [ordered]@{
                name = $_.Name
                driver = $_.DriverVersion
                mode = $_.VideoModeDescription
            }
        }
    )
    motherboard = [ordered]@{
        manufacturer = $Board.Manufacturer
        product = $Board.Product
        bios = $BIOS.SMBIOSBIOSVersion
        biosDate = $BIOSDate
    }
    storage = @(
        $Disks | ForEach-Object {
            [ordered]@{
                model = $_.Model
                sizeGB = [math]::Round(([double]$_.Size / 1GB), 0)
                interface = $_.InterfaceType
            }
        }
    )
    security = [ordered]@{
        secureBoot = $SecureBoot
        tpm = $TPMStatus
        defender = $DefenderStatus
        firewall = $FirewallStatus
        bitlocker = $BitLockerStatus
        rebootPending = $RebootRequired
    }
    topCpu = @($TopCPU)
    topRam = @($TopRAM)
    network = @(
        ($Adapters | Where-Object Status -eq "Up") | ForEach-Object {
            $Alias = $_.Name
            $IPs = @($NetIP | Where-Object InterfaceAlias -eq $Alias | Select-Object -ExpandProperty IPAddress)
            [ordered]@{
                name = $Alias
                description = $_.InterfaceDescription
                speed = $_.LinkSpeed
                ipv4 = ($IPs -join ", ")
                mac = $_.MacAddress
            }
        }
    )
}

# ================================================================
# MODO JSON
# ================================================================

if ($Script:Json) {
    $ReportObject | ConvertTo-Json -Depth 8
    # sigue para permitir export si se combina
}

# ================================================================
# MODO QUIET
# ================================================================

if ($Script:Quiet -and -not $Script:Json) {
    Write-Host ("PC DASH | {0} | Score {1}/100 [{2}] | RAM DDR5-{3} | CPU {4}% | Temp {5}" -f `
        $env:COMPUTERNAME, $Score, $ScoreLabel, $RAMConfigured, $CPULoadNum, $CPUTemp)

    if ($BaselineDiffs.Count -gt 0) {
        foreach ($D in $BaselineDiffs) {
            Write-Host "  ! $D" -ForegroundColor Yellow
        }
    }
}

# ================================================================
# UI CONSOLA COMPLETA
# ================================================================

if ($Script:ConsoleUI) {

    Complete-CollectProgress
    Start-Sleep -Milliseconds 250
    Clear-Host

    Write-Host ""
    Write-Host "  ██████╗  ██████╗    ██████╗  █████╗ ███████╗██╗  ██╗" -ForegroundColor Cyan
    Write-Host "  ██╔══██╗██╔════╝    ██╔══██╗██╔══██╗██╔════╝██║  ██║" -ForegroundColor Cyan
    Write-Host "  ██████╔╝██║         ██║  ██║███████║███████╗███████║" -ForegroundColor Cyan
    Write-Host "  ██╔═══╝ ██║         ██║  ██║██╔══██║╚════██║██╔══██║" -ForegroundColor Cyan
    Write-Host "  ██║     ╚██████╗    ██████╔╝██║  ██║███████║██║  ██║" -ForegroundColor Cyan
    Write-Host "  ╚═╝      ╚═════╝    ╚═════╝ ╚═╝  ╚═╝╚══════╝╚═╝  ╚═╝" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "           Hardware & Diagnostics  ·  v$($Script:Version)" -ForegroundColor White
    Write-Host "                 $ScanDate" -ForegroundColor DarkGray
    Write-BrandInline -Before "            Impulsado por " -BeforeColor DarkGray

    Write-Title "SALUD DEL SISTEMA"
    Write-Host ""
    Write-Host "  Score general              : " -NoNewline -ForegroundColor DarkGray
    Write-Host "$Score / 100  [$ScoreLabel]" -ForegroundColor $ScoreColor
    Write-Bar "Carga CPU" $CPULoadNum
    Write-Bar "Uso RAM" $RAMUsedPercent

    if ($ScoreDeductions.Count -gt 0) {
        Write-Host ""
        Write-Host "  Para llegar a 100:" -ForegroundColor Yellow
        foreach ($Hit in $ScoreDeductions) {
            Write-Host ("    -{0} pts  {1}" -f $Hit.Points, $Hit.Why) -ForegroundColor Yellow
            Write-Host ("            → {0}" -f $Hit.Fix) -ForegroundColor DarkGray
        }
    }
    else {
        Write-Host ""
        Write-Host "  Score perfecto — no hay pendientes." -ForegroundColor Green
    }

    Write-Section "◈" "COMPARACION BASELINE"
    if ($PreviousBaseline) {
        Write-Info "Ultimo scan" ([datetime]$PreviousBaseline.Timestamp).ToString("dd/MM/yyyy HH:mm")
        Write-Info "Score anterior" "$($PreviousBaseline.Score) / 100"
        Write-Info "RAM anterior" "DDR5-$($PreviousBaseline.RAMConfigured)"
        Write-Info "Clock anterior" (Format-MHz $PreviousBaseline.CPUClockMHz)

        if ($BaselineDiffs.Count -eq 0) {
            Write-Status "Cambios relevantes" "Sin regresiones detectadas" "OK"
        }
        else {
            foreach ($D in $BaselineDiffs) {
                Write-Status "Cambio" $D "WARN"
            }
        }
    }
    else {
        Write-Info "Baseline" "Primera ejecucion — guardado para proximos scans"
    }

    Write-Section "▣" "WINDOWS"
    Write-Info "Equipo" $env:COMPUTERNAME
    Write-Info "Usuario" "$env:USERDOMAIN\$env:USERNAME"
    Write-Info "Sistema" $OS.Caption
    Write-Info "Version" $OS.Version
    Write-Info "Build" $OS.BuildNumber
    Write-Info "Arquitectura" $OS.OSArchitecture
    Write-Info "Activacion" $WindowsActivation $(if ($WindowsActivation -eq "ACTIVADO") { "Green" } else { "Yellow" })
    Write-Info "Ultimo arranque" $Uptime
    Write-Info "Fecha arranque" $BootTimeFormatted
    Write-Info "Plan de energia" $PowerPlanName
    Write-Info "Virtualizacion" $Virtualization

    Write-Section "◈" "PROCESADOR"
    Write-Info "Modelo" $CPUName
    Write-Info "Fabricante" $CPU.Manufacturer
    Write-Info "Nucleos" $CPU.NumberOfCores
    Write-Info "Hilos" $CPU.NumberOfLogicalProcessors
    Write-Info "Uso actual" "$CPULoadNum %" $(if ($CPULoadNum -lt 70) { "Green" } elseif ($CPULoadNum -lt 90) { "Yellow" } else { "Red" })
    Write-Info "Temperatura" $CPUTemp $(if ($CPUTemp -eq "N/D") { "DarkGray" } else { "White" })
    Write-Info "Fuente temp" $TempSource
    if ($GPUTemp -ne "N/D") { Write-Info "Temp GPU" $GPUTemp }
    Write-Info "Clock actual WMI" (Format-MHz $CPUClockCurrent)
    Write-Info "Clock max WMI" (Format-MHz $CPUClockMax)
    Write-Info "Boost teorico" $CPUBoost "Green"
    Write-Info "Cache L2" "$($CPU.L2CacheSize) KB"
    Write-Info "Cache L3" "$($CPU.L3CacheSize) KB"
    Write-Info "Socket" $CPU.SocketDesignation

    if ($TempSource -eq "N/D" -or $TempSource -match "ACPI") {
        if ($Script:Full) {
            Write-Host "  Tip: abre LibreHardwareMonitor (con WMI) para temps reales." -ForegroundColor DarkGray
        }
        else {
            Write-Host "  Tip: temps LHM solo con -Full (o ACPI si el firmware lo expone)." -ForegroundColor DarkGray
        }
    }

    Write-Section "◆" "PLACA MADRE"
    Write-Info "Fabricante" $Board.Manufacturer
    Write-Info "Modelo" $Board.Product
    Write-Info "Version" $Board.Version
    Write-Info "Serial placa" (Safe-Value $Board.SerialNumber)
    Write-Info "UUID sistema" (Safe-Value $CSProduct.UUID)
    Write-Info "Socket" $CPU.SocketDesignation

    Write-Section "◆" "BIOS / UEFI"
    Write-Info "Fabricante" $BIOS.Manufacturer
    Write-Info "Version" $BIOS.SMBIOSBIOSVersion
    Write-Info "Fecha" $BIOSDate

    Write-Section "▣" "MEMORIA RAM / EXPO"
    Write-Info "Memoria total" "$RAMTotalGB GB" "Green"
    Write-Info "En uso" "$RAMUsedGB GB ($RAMUsedPercent %)"
    Write-Info "Libre" "$RAMFreeGB GB"
    Write-Info "Modulos" "$($RAM.Count)"
    Write-Info "Canales detectados" "$RAMChannels"
    Write-Info "Velocidad SPD" "$RAMSPD MT/s"
    Write-Info "Velocidad configurada" "$RAMConfigured MT/s" "Green"
    Write-Info "Voltaje reportado" $RAMVoltage

    if ($RAMConfigured -ge 6000) { Write-Status "EXPO / velocidad" "DDR5-$RAMConfigured MT/s" "OK" }
    else { Write-Status "EXPO / velocidad" "DDR5-$RAMConfigured MT/s" "WARN" }

    if ($RAM.Count -eq 2 -or $RAM.Count -eq 4) { Write-Status "Configuracion RAM" "$($RAM.Count) modulos" "OK" }
    else { Write-Status "Configuracion RAM" "$($RAM.Count) modulo(s)" "WARN" }

    $ModuleNumber = 1
    foreach ($Stick in $RAM) {
        $GB = [math]::Round(([double]$Stick.Capacity / 1GB), 0)
        Write-Host ""
        Write-Host "  ┌─ MODULO #$ModuleNumber" -ForegroundColor DarkCyan
        Write-Host "  │  Fabricante : $($Stick.Manufacturer)" -ForegroundColor Gray
        Write-Host "  │  Modelo     : $(([string]$Stick.PartNumber).Trim())" -ForegroundColor Gray
        Write-Host "  │  Capacidad  : $GB GB" -ForegroundColor Gray
        Write-Host "  │  SPD        : $($Stick.Speed) MT/s" -ForegroundColor Gray
        Write-Host "  │  Configurada: $($Stick.ConfiguredClockSpeed) MT/s" -ForegroundColor Green
        Write-Host "  │  Banco      : $($Stick.BankLabel)" -ForegroundColor Gray
        Write-Host "  │  Slot       : $($Stick.DeviceLocator)" -ForegroundColor Gray
        Write-Host "  └────────────────────────────────────────────" -ForegroundColor DarkGray
        $ModuleNumber++
    }

    Write-Section "▣" "GRAFICOS / iGPU"
    foreach ($Card in $GPU) {
        $AdapterRAM = "No fiable para iGPU"
        if ($Card.AdapterRAM -and $Card.AdapterRAM -gt 0 -and $Card.AdapterRAM -ne 0xFFFFFFFF) {
            $AdapterRAM = "$([math]::Round($Card.AdapterRAM / 1GB, 2)) GB reportados por Windows"
        }

        $DriverDate = "N/D"
        try {
            if ($Card.DriverDate) {
                if ($Card.DriverDate -is [DateTime]) { $DriverDate = $Card.DriverDate.ToString("dd/MM/yyyy") }
                else {
                    $DriverDate = [Management.ManagementDateTimeConverter]::ToDateTime($Card.DriverDate).ToString("dd/MM/yyyy")
                }
            }
        }
        catch {}

        Write-Host ""
        Write-Host "  ┌─ $($Card.Name)" -ForegroundColor DarkCyan
        Write-Host "  │  Driver       : $($Card.DriverVersion)" -ForegroundColor Gray
        Write-Host "  │  Fecha driver : $DriverDate" -ForegroundColor Gray
        Write-Host "  │  Memoria WMI  : $AdapterRAM" -ForegroundColor Gray
        Write-Host "  │  Resolucion   : $($Card.VideoModeDescription)" -ForegroundColor Gray
        Write-Host "  │  Estado       : $($Card.Status)" -ForegroundColor Gray
        Write-Host "  └────────────────────────────────────────────" -ForegroundColor DarkGray
    }

    if ($MonitorInfo.Count -gt 0) {
        Write-Section "▣" "MONITORES"
        $MonitorIndex = 1
        foreach ($Mon in $MonitorInfo) {
            $label = $Mon.Name
            if ($Mon.Primary) { $label = "$label (principal)" }
            $res = if ($Mon.Resolution -and $Mon.Resolution -ne "N/D") { $Mon.Resolution } else { "N/D" }
            Write-Info "Pantalla $MonitorIndex" "$label · $res"
            $MonitorIndex++
        }
    }

    Write-Section "▣" "ALMACENAMIENTO"
    foreach ($Disk in $Disks) {
        $SizeGB = [math]::Round(([double]$Disk.Size / 1GB), 0)
        $Health = "N/D"
        $MediaType = Safe-Value $Disk.MediaType
        $BusType = Safe-Value $Disk.InterfaceType

        $MatchPD = $PhysicalDisks | Where-Object {
            $_.FriendlyName -eq $Disk.Model -or $_.DeviceId -eq $Disk.Index
        } | Select-Object -First 1

        if ($MatchPD) {
            $Health = Safe-Value $MatchPD.HealthStatus
            if ($MatchPD.MediaType) { $MediaType = $MatchPD.MediaType }
            if ($MatchPD.BusType) { $BusType = $MatchPD.BusType }
        }

        $HealthColor = "Gray"
        if ($Health -eq "Healthy") { $HealthColor = "Green" }
        elseif ($Health -ne "N/D") { $HealthColor = "Red" }

        Write-Host ""
        Write-Host "  ┌─ $($Disk.Model)" -ForegroundColor DarkCyan
        Write-Host "  │  Capacidad : $SizeGB GB" -ForegroundColor Gray
        Write-Host "  │  Interfaz  : $BusType" -ForegroundColor Gray
        Write-Host "  │  Tipo      : $MediaType" -ForegroundColor Gray
        Write-Host "  │  Salud     : $Health" -ForegroundColor $HealthColor
        Write-Host "  │  Serial    : $(([string]$Disk.SerialNumber).Trim())" -ForegroundColor Gray
        Write-Host "  └────────────────────────────────────────────" -ForegroundColor DarkGray
    }

    Write-Host ""
    Write-Host "  PARTICIONES" -ForegroundColor DarkCyan
    foreach ($Volume in $Volumes) {
        if ($Volume.Size -gt 0) {
            $SizeGB = [math]::Round(([double]$Volume.Size / 1GB), 1)
            $FreeGB = [math]::Round(([double]$Volume.FreeSpace / 1GB), 1)
            $UsedPercent = [math]::Round((1 - ($Volume.FreeSpace / $Volume.Size)) * 100, 0)
            Write-Host ""
            Write-Host "  $($Volume.DeviceID)  $(Safe-Value $Volume.VolumeName '')" -ForegroundColor Cyan
            Write-Info "Sistema archivos" (Safe-Value $Volume.FileSystem)
            Write-Info "Capacidad" "$SizeGB GB"
            Write-Info "Libre" "$FreeGB GB"
            Write-Bar "Usado" $UsedPercent
        }
    }

    Write-Section "⌁" "RED"
    $UpAdapters = @($Adapters | Where-Object { $_.Status -eq "Up" })
    $DownAdapters = @($Adapters | Where-Object { $_.Status -ne "Up" })
    Write-Info "Activos" "$($UpAdapters.Count)"
    Write-Info "Inactivos" "$($DownAdapters.Count)"

    foreach ($Adapter in $UpAdapters) {
        $IPs = @($NetIP | Where-Object { $_.InterfaceAlias -eq $Adapter.Name } | Select-Object -ExpandProperty IPAddress)
        $IPText = if ($IPs.Count -gt 0) { ($IPs -join ", ") } else { "N/D" }
        Write-Host ""
        Write-Host "  ┌─ $($Adapter.Name)" -ForegroundColor DarkCyan
        Write-Host "  │  Estado      : $($Adapter.Status)" -ForegroundColor Green
        Write-Host "  │  Descripcion : $($Adapter.InterfaceDescription)" -ForegroundColor Gray
        Write-Host "  │  Velocidad   : $($Adapter.LinkSpeed)" -ForegroundColor Green
        Write-Host "  │  IPv4        : $IPText" -ForegroundColor White
        Write-Host "  │  MAC         : $($Adapter.MacAddress)" -ForegroundColor Gray
        Write-Host "  └────────────────────────────────────────────" -ForegroundColor DarkGray
    }

    if ($DownAdapters.Count -gt 0) {
        Write-Host ""
        Write-Host "  Adaptadores inactivos:" -ForegroundColor DarkGray
        foreach ($Adapter in $DownAdapters) {
            Write-Host "    • $($Adapter.Name) — $($Adapter.InterfaceDescription)" -ForegroundColor DarkGray
        }
    }

    Write-Section "◆" "SEGURIDAD DE WINDOWS"
    Write-Info "Secure Boot" $SecureBoot
    Write-Info "TPM" $TPMStatus
    Write-Info "BitLocker C:" $BitLockerStatus
    Write-Info "Microsoft Defender" $DefenderStatus
    Write-Info "Firewall" $FirewallStatus
    Write-Info "Reinicio pendiente" $RebootRequired

    Write-Section "▣" "WINSAT (ultimo assessment)"
    if ($WinSATAssessed) {
        Write-Info "Indice WEI (SPR)" (Format-WinSATScore $WinSATSPR)
        Write-Info "CPU" (Format-WinSATScore $WinSATCPU)
        Write-Info "Memoria" (Format-WinSATScore $WinSATMem)
        Write-Info "Graficos" (Format-WinSATScore $WinSATGfx)
        Write-Info "Gaming (D3D)" (Format-WinSATScore $WinSATD3D)
        Write-Info "Disco" (Format-WinSATScore $WinSATDisk)
        Write-Host "  Tip: regenerar aparte con  winsat formal  (admin; tarda varios minutos)." -ForegroundColor DarkGray
    }
    else {
        Write-Status "WinSAT" "Sin assessment previo (N/D)" "INFO"
        Write-Host "  Para medirlo (PowerShell Admin, aparte del dashboard):" -ForegroundColor DarkGray
        Write-Host "    winsat formal" -ForegroundColor White
        Write-Host "    Get-CimInstance Win32_WinSAT" -ForegroundColor White
    }

    Write-Section "▶" "TOP PROCESOS"
    Write-Host "  Por tiempo CPU (acumulado desde inicio del proceso):" -ForegroundColor DarkGray
    foreach ($P in $TopCPU) {
        Write-Host ("  • {0,-22} PID {1,-7} CPU {2,8} s   RAM {3,8} MB" -f $P.Name, $P.PID, $P.CPU, $P.RAM) -ForegroundColor White
    }
    Write-Host ""
    Write-Host "  Por uso de RAM:" -ForegroundColor DarkGray
    foreach ($P in $TopRAM) {
        Write-Host ("  • {0,-22} PID {1,-7} RAM {2,8} MB   CPU {3,8} s" -f $P.Name, $P.PID, $P.RAM, $P.CPU) -ForegroundColor White
    }

    if ($Script:Full) {
        Write-Section "▶" "PROGRAMAS DE INICIO"
        if ($StartupApps.Count -gt 0) {
            Write-Info "Entradas detectadas" "$($StartupApps.Count)"
            foreach ($App in ($StartupApps | Select-Object -First 15)) {
                Write-Host "  • " -NoNewline -ForegroundColor DarkGray
                Write-Host (Safe-Value $App.Name) -ForegroundColor White
                Write-Host "    $(Safe-Value $App.Location)" -ForegroundColor DarkGray
            }
            if ($StartupApps.Count -gt 15) {
                Write-Host "  ... y $($StartupApps.Count - 15) entradas mas." -ForegroundColor DarkGray
            }
        }
        else {
            Write-Info "Entradas detectadas" "0"
        }
    }

    Write-Title "DIAGNOSTICO AUTOMATICO"

    if ($RAMConfigured -ge 6000) { Write-Status "RAM / EXPO" "DDR5-$RAMConfigured MT/s" "OK" }
    else { Write-Status "RAM / EXPO" "DDR5-$RAMConfigured MT/s" "WARN" }

    if ($RAM.Count -eq 2 -or $RAM.Count -eq 4) { Write-Status "RAM" "$RAMTotalGB GB / $($RAM.Count) modulos" "OK" }
    else { Write-Status "RAM" "$RAMTotalGB GB / $($RAM.Count) modulo(s)" "WARN" }

    if ($GPU.Count -gt 0) { Write-Status "GPU / iGPU" "$($GPU.Count) detectada(s)" "OK" }
    else { Write-Status "GPU / iGPU" "No detectada" "BAD" }

    if ($Disks.Count -gt 0) { Write-Status "Almacenamiento" "$($Disks.Count) disco(s)" "OK" }
    else { Write-Status "Almacenamiento" "No detectado" "BAD" }

    $Unhealthy = @($PhysicalDisks | Where-Object { $_.HealthStatus -and $_.HealthStatus -ne "Healthy" })
    if ($Unhealthy.Count -eq 0 -and $PhysicalDisks.Count -gt 0) { Write-Status "Salud discos" "Healthy" "OK" }
    elseif ($Unhealthy.Count -gt 0) { Write-Status "Salud discos" "$($Unhealthy.Count) con problema" "BAD" }

    if ($CDrive) {
        $FreePercent = ($CDrive.FreeSpace / $CDrive.Size) * 100
        if ($FreePercent -gt 20) { Write-Status "Espacio C:" "$([math]::Round($FreePercent,0))% libre" "OK" }
        elseif ($FreePercent -gt 10) { Write-Status "Espacio C:" "$([math]::Round($FreePercent,0))% libre" "WARN" }
        else { Write-Status "Espacio C:" "$([math]::Round($FreePercent,0))% libre" "BAD" }
    }

    if ($Ethernet) {
        $LinkSpeed = $Ethernet.LinkSpeed
        if ($LinkSpeed -match "100 Mbps") {
            Write-Status "Ethernet" "$LinkSpeed (enlace local; no es la velocidad del ISP)" "INFO"
        }
        else { Write-Status "Ethernet" $LinkSpeed "OK" }
    }

    if ($SecureBoot -eq "ACTIVO") { Write-Status "Secure Boot" "ACTIVO" "OK" }
    elseif ($SecureBoot -eq "DESACTIVADO") { Write-Status "Secure Boot" "DESACTIVADO" "WARN" }

    if ($TPMStatus -eq "ACTIVO / LISTO") { Write-Status "TPM" "ACTIVO / LISTO" "OK" }
    elseif ($TPMStatus -eq "DETECTADO / NO LISTO") { Write-Status "TPM" "Detectado / no listo" "WARN" }
    elseif ($TPMStatus -eq "NO DETECTADO") { Write-Status "TPM" "NO DETECTADO" "WARN" }

    if ($DefenderStatus -match "ON") { Write-Status "Defender" "Proteccion activa" "OK" }
    elseif ($DefenderStatus -match "OFF") { Write-Status "Defender" "Proteccion desactivada" "WARN" }

    if ($FirewallStatus -eq "ACTIVO") { Write-Status "Firewall" "ACTIVO" "OK" }
    elseif ($FirewallStatus -ne "N/D") { Write-Status "Firewall" $FirewallStatus "WARN" }

    if ($RebootRequired -eq "SI") { Write-Status "Windows" "Reinicio pendiente" "WARN" }
    elseif ($RebootRequired -eq "NO") { Write-Status "Windows" "Sin reinicio pendiente" "OK" }

    if ($null -ne $CPUTempNum) {
        if ($CPUTempNum -ge 90) { Write-Status "Temperatura" $CPUTemp "BAD" }
        elseif ($CPUTempNum -ge 80) { Write-Status "Temperatura" $CPUTemp "WARN" }
        else { Write-Status "Temperatura" "$CPUTemp ($TempSource)" "OK" }
    }
    else {
        Write-Status "Temperatura" "N/D — abrir LibreHardwareMonitor" "INFO"
    }

    Write-Status "Score salud" "$Score / 100 — $ScoreLabel" $(
        if ($Score -ge 75) { "OK" } elseif ($Score -ge 60) { "WARN" } else { "BAD" }
    )

    if ($WinSATAssessed) {
        Write-Status "WinSAT SPR" (Format-WinSATScore $WinSATSPR) "INFO"
    }
    else {
        Write-Status "WinSAT" "Sin assessment — ver README" "INFO"
    }

    Write-Title "OPTIMIZACION (WINUTIL — OPCIONAL)"
    Write-Host ""
    Write-Host "  Tweaks detectados (solo lectura):" -ForegroundColor Yellow
    Write-Status "Minimal" $WinUtilMinimalCoverage.Summary $(if ($WinUtilMinimalCoverage.Complete) { "OK" } elseif ($WinUtilMinimalCoverage.Applied -gt 0) { "WARN" } else { "INFO" })
    Write-Status "Standard" $WinUtilStandardCoverage.Summary $(if ($WinUtilStandardCoverage.Complete) { "OK" } elseif ($WinUtilStandardCoverage.Applied -gt 0) { "WARN" } else { "INFO" })
    foreach ($Tw in $WinUtilTweakResults) {
        if ($Tw.Kind -eq "puntual") {
            Write-Status $Tw.Name "Accion puntual — no verificable despues" "INFO"
        }
        elseif ($Tw.State -eq "Aplicado") {
            Write-Status $Tw.Name "Aplicado" "OK"
        }
        elseif ($Tw.State -eq "Parcial") {
            Write-Status $Tw.Name "Parcial ($($Tw.Detail))" "WARN"
        }
        else {
            Write-Status $Tw.Name "Pendiente ($($Tw.Detail))" "INFO"
        }
    }
    Write-Host ""
    Write-Host "  $WinUtilDetectNote" -ForegroundColor DarkGray
    Write-Host ""
    Write-Host "  Preset sugerido : " -NoNewline -ForegroundColor DarkGray
    Write-Host $WinUtilPreset -ForegroundColor Cyan
    Write-Host "  $($WinUtilPresetWhy)" -ForegroundColor DarkGray
    Write-Host ""
    Write-Host "  Como aplicar $WinUtilPreset (paso a paso):" -ForegroundColor Yellow
    foreach ($Step in $WinUtilSteps) {
        Write-Host "  $Step" -ForegroundColor White
    }
    Write-Host ""
    Write-Host "  Atajo (aplica el preset sin GUI, Admin):" -ForegroundColor DarkGray
    Write-Host "  $WinUtilAutoCmd" -ForegroundColor DarkCyan
    Write-Host ""
    foreach ($Rec in $WinUtilRecs) {
        Write-Host "  • $Rec" -ForegroundColor DarkGray
    }
    Write-Host ""
    Write-Host "  Repo: $($Script:WinUtilRepo)" -ForegroundColor DarkGray

    Write-Title "RESUMEN DEL EQUIPO"
    Write-Host ""
    Write-Host "  CPU          : " -NoNewline -ForegroundColor DarkGray
    Write-Host $CPUName -ForegroundColor Green
    Write-Host "  RAM          : " -NoNewline -ForegroundColor DarkGray
    Write-Host "$RAMTotalGB GB / DDR5-$RAMConfigured" -ForegroundColor Green
    Write-Host "  GPU          : " -NoNewline -ForegroundColor DarkGray
    Write-Host $(if ($GPU.Count) { $GPU[0].Name } else { "N/D" }) -ForegroundColor $(if ($GPU.Count) { "White" } else { "Red" })
    Write-Host "  Motherboard  : " -NoNewline -ForegroundColor DarkGray
    Write-Host $Board.Product -ForegroundColor White
    Write-Host "  BIOS         : " -NoNewline -ForegroundColor DarkGray
    Write-Host "$($BIOS.SMBIOSBIOSVersion) / $BIOSDate" -ForegroundColor White
    Write-Host "  Almacenamiento: " -NoNewline -ForegroundColor DarkGray
    Write-Host "$($Disks.Count) disco(s)" -ForegroundColor White
    Write-Host "  Windows      : " -NoNewline -ForegroundColor DarkGray
    Write-Host "$($OS.Caption) / Build $($OS.BuildNumber)" -ForegroundColor White
    Write-Host "  Secure Boot  : " -NoNewline -ForegroundColor DarkGray
    Write-Host $SecureBoot -ForegroundColor White
    Write-Host "  TPM          : " -NoNewline -ForegroundColor DarkGray
    Write-Host $TPMStatus -ForegroundColor White
    Write-Host "  Salud        : " -NoNewline -ForegroundColor DarkGray
    Write-Host "$Score / 100 [$ScoreLabel]" -ForegroundColor $ScoreColor

    Write-Host ""
    Write-Host "╔══════════════════════════════════════════════════════════════╗" -ForegroundColor Green
    Write-Host "║                 ✓ ANALISIS COMPLETADO                      ║" -ForegroundColor Green
    Write-Host "╚══════════════════════════════════════════════════════════════╝" -ForegroundColor Green
    Write-Host ""
    Write-Host "  Fecha: $ScanDate" -ForegroundColor DarkGray
    Write-Host ""
    Write-BrandInline -Before "  Impulsado por " -BeforeColor DarkGray
    Write-Host "  Instagram: $($Script:InstagramUrl)" -ForegroundColor White
    Write-Host ""
    Write-Host "  Escanea el QR:" -ForegroundColor DarkGray
    Write-Host ""

    $QR = @(
        "█████████████████████████████████████",
        "█████████████████████████████████████",
        "████ ▄▄▄▄▄ ██▄█▀▄█▄█▀▀ ▄▀█ ▄▄▄▄▄ ████",
        "████ █   █ ██   █▀▄▄▀▄▀▄▄█ █   █ ████",
        "████ █▄▄▄█ █▀  ▀███▀▀▀█▀▄█ █▄▄▄█ ████",
        "████▄▄▄▄▄▄▄█▄▀ █ ▀▄▀ ▀ █ █▄▄▄▄▄▄▄████",
        "████ █▀▄█ ▄█ ▄ █ ▀▄▀ ▀▀▄▀ ▀▄█▀██▀████",
        "████▀█▀▄▀█▄ ▄▄ █▄ ▄▄▀██▄███▀▄▄  █████",
        "████▀██▄ ▄▄█▀▀█  ▀    █   ▄▄█▄█▄▄████",
        "████▄▄▄██▄▄▀▀▄ ▄█▄▄▀  ▀█▄▄ ▀█ ▄ ▄████",
        "████████ █▄█▀█▀▄  ▀█ ▄▀▄▄▄▀ █▀█▄▀████",
        "████▄█▀ ▄▀▄▄▀▀▄▄██ █▄ ▄▀ ▀▄█▀██  ████",
        "████▄█▄█▄█▄█▀▀█ ▄█▀█ ██  ▄▄▄ █ ▀▀████",
        "████ ▄▄▄▄▄ █▀▄ ███▀█ ▄▀▀ █▄█ ▀▀▄█████",
        "████ █   █ █▀▀█▄ ██▄▄▄▄▀▄▄   ▀▀▀▄████",
        "████ █▄▄▄█ ██  █▄█▄██▀█  ▀██▄▄▄▀▄████",
        "████▄▄▄▄▄▄▄█▄▄██████▄▄██▄▄███▄█▄█████",
        "█████████████████████████████████████"
    )
    foreach ($Line in $QR) { Write-Host "  $Line" -ForegroundColor White }
    Write-Host ""
    Write-Host "  $($Script:InstagramUrl)" -ForegroundColor DarkCyan
    Write-Host ""
    Write-Host "  Tip: -ExportHtml  |  -Export  |  -Quiet  |  -Json  |  -Full  |  -NoWinUtilPrompt" -ForegroundColor DarkGray
    Write-Host "  WinSAT formal (aparte, admin): winsat formal" -ForegroundColor DarkGray
    Write-Host ""
}

# ================================================================
# EXPORT TXT
# ================================================================

if ($Script:ExportTxt) {
    $ExportPath = Join-Path $ExportDir ("PC-DASH-Report-{0}.txt" -f (Get-Date -Format "yyyyMMdd-HHmmss"))

    $Txt = @"
PC DASH v$($Script:Version) — Informe
Impulsado por $($Script:Brand)
Fecha: $ScanDate
Sitio: $($Script:WebsiteUrl)
Instagram: $($Script:InstagramUrl)

SALUD: $Score / 100 [$ScoreLabel]
Observaciones: $(if ($ScoreDeductions.Count) { ($ScoreDeductions | ForEach-Object { "-$($_.Points) $($_.Why) => $($_.Fix)" }) -join "; " } else { "Ninguna" })
Baseline: $(if ($BaselineDiffs.Count) { $BaselineDiffs -join "; " } else { "Sin regresiones" })

CPU: $CPUName
Temp: $CPUTemp ($TempSource)
RAM: $RAMTotalGB GB / DDR5-$RAMConfigured
GPU: $(if ($GPU.Count) { $GPU[0].Name } else { "N/D" })
Motherboard: $($Board.Product)
BIOS: $($BIOS.SMBIOSBIOSVersion) / $BIOSDate
Windows: $($OS.Caption) / Build $($OS.BuildNumber)
Activacion: $WindowsActivation
Uptime: $Uptime
Plan energia: $PowerPlanName
Secure Boot: $SecureBoot
TPM: $TPMStatus
Defender: $DefenderStatus
Firewall: $FirewallStatus
BitLocker C:: $BitLockerStatus
Ethernet: $(if ($Ethernet) { $Ethernet.LinkSpeed } else { "N/D" })

WINSAT (ultimo assessment, solo lectura):
$(if ($WinSATAssessed) {
  "SPR $(Format-WinSATScore $WinSATSPR) | CPU $(Format-WinSATScore $WinSATCPU) | Mem $(Format-WinSATScore $WinSATMem) | GFX $(Format-WinSATScore $WinSATGfx) | D3D $(Format-WinSATScore $WinSATD3D) | Disk $(Format-WinSATScore $WinSATDisk)"
} else {
  "Sin assessment. Regenerar aparte (admin): winsat formal  →  Get-CimInstance Win32_WinSAT"
})

WINUTIL (puente — no aplicado por PC DASH):
Estado detectado: $WinUtilDetectNote
Minimal: $($WinUtilMinimalCoverage.Summary)
Standard: $($WinUtilStandardCoverage.Summary)
$(($WinUtilTweakResults | ForEach-Object { "- $($_.Name): $($_.State) ($($_.Detail))" }) -join "`n")
Preset sugerido: $WinUtilPreset
Pasos:
$(($WinUtilSteps | ForEach-Object { $_ }) -join "`n")
Atajo: $WinUtilAutoCmd
$(($WinUtilRecs | ForEach-Object { "- $_" }) -join "`n")

Sitio: $($Script:WebsiteUrl)
Instagram: $($Script:InstagramUrl)

TOP CPU:
$(($TopCPU | ForEach-Object { "- $($_.Name) PID $($_.PID) CPU $($_.CPU)s RAM $($_.RAM)MB" }) -join "`n")

TOP RAM:
$(($TopRAM | ForEach-Object { "- $($_.Name) PID $($_.PID) RAM $($_.RAM)MB" }) -join "`n")
"@

    Set-Content -Path $ExportPath -Value $Txt -Encoding UTF8
    if (-not $Script:Json) {
        Write-Host "  Informe TXT: $ExportPath" -ForegroundColor Green
    }
}

# ================================================================
# EXPORT HTML (informe cliente)
# ================================================================

if ($Script:ExportHtml) {
    $HtmlPath = Join-Path $ExportDir ("PC-DASH-Report-{0}.html" -f (Get-Date -Format "yyyyMMdd-HHmmss"))

    $ScoreCss = switch ($ScoreLabel) {
        "EXCELENTE" { "#1f7a3f" }
        "BUENO" { "#1f7a3f" }
        "ACEPTABLE" { "#b58100" }
        default { "#b33a3a" }
    }

    $NotesHtml = if ($ScoreDeductions.Count) {
        "<p><strong>Para llegar a 100:</strong></p><ul>" + (
            ($ScoreDeductions | ForEach-Object {
                "<li><strong>-$($_.Points) pts</strong> — $(Escape-Html $_.Why)<br/><span class='muted'>$(Escape-Html $_.Fix)</span></li>"
            }) -join ""
        ) + "</ul>"
    } else {
        "<p class='ok'>Score perfecto — no hay pendientes.</p>"
    }

    $BaselineHtml = if ($BaselineDiffs.Count) {
        "<ul>" + (($BaselineDiffs | ForEach-Object { "<li>" + (Escape-Html $_) + "</li>" }) -join "") + "</ul>"
    } elseif ($PreviousBaseline) {
        "<p class='ok'>Sin regresiones vs baseline anterior.</p>"
    } else {
        "<p class='muted'>Primera medicion - baseline guardado.</p>"
    }

    $TopCpuHtml = ($TopCPU | ForEach-Object {
        "<tr><td>" + (Escape-Html $_.Name) + "</td><td>$($_.PID)</td><td>$($_.CPU) s</td><td>$($_.RAM) MB</td></tr>"
    }) -join ""

    $TopRamHtml = ($TopRAM | ForEach-Object {
        "<tr><td>" + (Escape-Html $_.Name) + "</td><td>$($_.PID)</td><td>$($_.RAM) MB</td><td>$($_.CPU) s</td></tr>"
    }) -join ""

    $DiskHtml = ""
    foreach ($DiskItem in $Disks) {
        $SizeGB = [math]::Round(([double]$DiskItem.Size / 1GB), 0)
        $Health = "N/D"
        $BusType = Safe-Value $DiskItem.InterfaceType
        $MediaType = Safe-Value $DiskItem.MediaType
        $Serial = ([string]$DiskItem.SerialNumber).Trim()
        $MatchPD = $PhysicalDisks | Where-Object {
            $_.FriendlyName -eq $DiskItem.Model -or $_.DeviceId -eq $DiskItem.Index
        } | Select-Object -First 1
        if ($MatchPD) {
            if ($MatchPD.HealthStatus) { $Health = [string]$MatchPD.HealthStatus }
            if ($MatchPD.BusType) { $BusType = [string]$MatchPD.BusType }
            if ($MatchPD.MediaType) { $MediaType = [string]$MatchPD.MediaType }
        }
        $DiskHtml += "<tr><td>" + (Escape-Html $DiskItem.Model) + "</td><td>$SizeGB GB</td><td>" + (Escape-Html $BusType) + "</td><td>" + (Escape-Html $MediaType) + "</td><td>" + (Escape-Html $Health) + "</td><td>" + (Escape-Html $Serial) + "</td></tr>"
    }

    $VolHtml = ""
    foreach ($Volume in $Volumes) {
        if ($Volume.Size -gt 0) {
            $SizeGB = [math]::Round(([double]$Volume.Size / 1GB), 1)
            $FreeGB = [math]::Round(([double]$Volume.FreeSpace / 1GB), 1)
            $UsedPct = [math]::Round((1 - ($Volume.FreeSpace / $Volume.Size)) * 100, 0)
            $VolHtml += "<tr><td>" + (Escape-Html $Volume.DeviceID) + "</td><td>" + (Escape-Html (Safe-Value $Volume.VolumeName "")) + "</td><td>" + (Escape-Html (Safe-Value $Volume.FileSystem)) + "</td><td>$SizeGB GB</td><td>$FreeGB GB</td><td>$UsedPct%</td></tr>"
        }
    }

    $RamModulesHtml = ""
    $ModuleNumber = 1
    foreach ($Stick in $RAM) {
        $GB = [math]::Round(([double]$Stick.Capacity / 1GB), 0)
        $RamModulesHtml += "<tr><td>#$ModuleNumber</td><td>" + (Escape-Html $Stick.Manufacturer) + "</td><td>" + (Escape-Html ([string]$Stick.PartNumber).Trim()) + "</td><td>$GB GB</td><td>$($Stick.Speed) MT/s</td><td>$($Stick.ConfiguredClockSpeed) MT/s</td><td>" + (Escape-Html $Stick.BankLabel) + "</td><td>" + (Escape-Html $Stick.DeviceLocator) + "</td></tr>"
        $ModuleNumber++
    }

    $GpuHtml = ""
    foreach ($Card in $GPU) {
        $AdapterRAM = "No fiable para iGPU"
        if ($Card.AdapterRAM -and $Card.AdapterRAM -gt 0 -and $Card.AdapterRAM -ne 0xFFFFFFFF) {
            $AdapterRAM = "$([math]::Round($Card.AdapterRAM / 1GB, 2)) GB reportados por Windows"
        }
        $DriverDate = "N/D"
        try {
            if ($Card.DriverDate) {
                if ($Card.DriverDate -is [DateTime]) { $DriverDate = $Card.DriverDate.ToString("dd/MM/yyyy") }
                else {
                    $DriverDate = [Management.ManagementDateTimeConverter]::ToDateTime($Card.DriverDate).ToString("dd/MM/yyyy")
                }
            }
        }
        catch {}
        $GpuHtml += "<tr><td>" + (Escape-Html $Card.Name) + "</td><td>" + (Escape-Html $Card.DriverVersion) + "</td><td>" + (Escape-Html $DriverDate) + "</td><td>" + (Escape-Html $AdapterRAM) + "</td><td>" + (Escape-Html $Card.VideoModeDescription) + "</td><td>" + (Escape-Html $Card.Status) + "</td></tr>"
    }

    $MonHtml = ""
    $MonitorIndex = 1
    foreach ($Mon in $MonitorInfo) {
        $primary = if ($Mon.Primary) { "Si" } else { "No" }
        $MonHtml += "<tr><td>$MonitorIndex</td><td>" + (Escape-Html $Mon.Name) + "</td><td>" + (Escape-Html $Mon.Resolution) + "</td><td>$primary</td></tr>"
        $MonitorIndex++
    }
    if (-not $MonHtml) { $MonHtml = "<tr><td colspan='4'>N/D</td></tr>" }

    $StartupSectionHtml = ""
    if ($Script:Full) {
        $StartupHtml = ""
        foreach ($App in ($StartupApps | Select-Object -First 20)) {
            $StartupHtml += "<tr><td>" + (Escape-Html (Safe-Value $App.Name)) + "</td><td>" + (Escape-Html (Safe-Value $App.Location)) + "</td></tr>"
        }
        if (-not $StartupHtml) { $StartupHtml = "<tr><td colspan='2'>Sin entradas</td></tr>" }
        $StartupSectionHtml = @"
    <div class="card">
      <h2><svg class="ico" viewBox="0 0 24 24"><path d="M5 4h14v4H5zM7 12h10M7 16h6M9 8v12"/></svg>Programas de inicio ($($StartupApps.Count))</h2>
      <table>
        <thead><tr><th>Nombre</th><th>Ubicacion</th></tr></thead>
        <tbody>$StartupHtml</tbody>
      </table>
    </div>
"@
    }

    $NetHtml = (($Adapters | Where-Object Status -eq "Up") | ForEach-Object {
        $IPs = @($NetIP | Where-Object InterfaceAlias -eq $_.Name | Select-Object -ExpandProperty IPAddress)
        "<tr><td>" + (Escape-Html $_.Name) + "</td><td>" + (Escape-Html $_.Status) + "</td><td>" + (Escape-Html $_.InterfaceDescription) + "</td><td>" + (Escape-Html $_.LinkSpeed) + "</td><td>" + (Escape-Html ($IPs -join ", ")) + "</td><td>" + (Escape-Html $_.MacAddress) + "</td></tr>"
    }) -join ""

    $NetDownHtml = ""
    foreach ($Adapter in ($Adapters | Where-Object Status -ne "Up")) {
        $NetDownHtml += "<tr><td>" + (Escape-Html $Adapter.Name) + "</td><td>" + (Escape-Html $Adapter.InterfaceDescription) + "</td></tr>"
    }
    if (-not $NetDownHtml) { $NetDownHtml = "<tr><td colspan='2'>Ninguno</td></tr>" }

    $GpuNameHtml = if ($GPU.Count) { Escape-Html $GPU[0].Name } else { "N/D" }
    $UserHtml = Escape-Html ("{0}\{1}" -f $env:USERDOMAIN, $env:USERNAME)
    $WinHtml = Escape-Html ("{0} / Build {1}" -f $OS.Caption, $OS.BuildNumber)
    $TempHtml = Escape-Html ("{0} ({1})" -f $CPUTemp, $TempSource)
    $RamHtml = Escape-Html ("{0} GB / DDR5-{1}" -f $RAMTotalGB, $RAMConfigured)
    $BiosHtml = Escape-Html ("{0} / {1}" -f $BIOS.SMBIOSBIOSVersion, $BIOSDate)
    $EthHtml = if ($Ethernet) { Escape-Html $Ethernet.LinkSpeed } else { "N/D" }
    $BrandLink = '<a class="brand-link" href="' + (Escape-Html $Script:WebsiteUrl) + '" target="_blank" rel="noopener"><span class="brand-estero">Estero</span> <span class="brand-software">Software</span></a>'
    $ExpoStatus = if ($RAMConfigured -ge 6000) { "OK · DDR5-$RAMConfigured MT/s" } else { "Revisar · DDR5-$RAMConfigured MT/s" }

    $WinSATHtml = if ($WinSATAssessed) {
        @"
      <div class="kv">
        <span>Indice WEI (SPR)</span><span>$(Escape-Html (Format-WinSATScore $WinSATSPR))</span>
        <span>CPU</span><span>$(Escape-Html (Format-WinSATScore $WinSATCPU))</span>
        <span>Memoria</span><span>$(Escape-Html (Format-WinSATScore $WinSATMem))</span>
        <span>Graficos</span><span>$(Escape-Html (Format-WinSATScore $WinSATGfx))</span>
        <span>Gaming (D3D)</span><span>$(Escape-Html (Format-WinSATScore $WinSATD3D))</span>
        <span>Disco</span><span>$(Escape-Html (Format-WinSATScore $WinSATDisk))</span>
      </div>
      <p class="muted" style="margin:12px 0 0;">Solo lectura del ultimo assessment. Para regenerar (Admin, aparte): <code>winsat formal</code> y luego <code>Get-CimInstance Win32_WinSAT</code>.</p>
"@
    } else {
        @"
      <p class="muted">Sin assessment previo. PC DASH no ejecuta <code>winsat formal</code> (stress / varios minutos).</p>
      <p style="margin:8px 0 0;">En PowerShell <strong>Admin</strong>, aparte:</p>
      <pre style="background:#f3f1ec;border:1px solid var(--line);border-radius:10px;padding:12px;overflow:auto;">winsat formal
Get-CimInstance Win32_WinSAT</pre>
"@
    }

    $WinUtilStepsHtml = "<ol style='margin:8px 0 12px;padding-left:1.25rem;'>" + (
        ($WinUtilSteps | ForEach-Object {
            $t = $_ -replace '^\d+\)\s*', ''
            "<li>" + (Escape-Html $t) + "</li>"
        }) -join ""
    ) + "</ol>"
    $WinUtilTweakRows = ($WinUtilTweakResults | ForEach-Object {
        $state = if ($_.Kind -eq "puntual") { "Puntual" } else { $_.State }
        "<tr><td>$(Escape-Html $_.Name)</td><td>$(Escape-Html $state)</td><td>$(Escape-Html $_.Detail)</td></tr>"
    }) -join ""
    $WinUtilDetectHtml = "<p><strong>Estado detectado:</strong> $(Escape-Html $WinUtilDetectNote)</p><p class='muted'>Minimal: $(Escape-Html $WinUtilMinimalCoverage.Summary) · Standard: $(Escape-Html $WinUtilStandardCoverage.Summary)</p><table><thead><tr><th>Tweak</th><th>Estado</th><th>Detalle</th></tr></thead><tbody>$WinUtilTweakRows</tbody></table>"
    $WinUtilHtml = "$WinUtilDetectHtml<p><strong>Preset sugerido:</strong> $(Escape-Html $WinUtilPreset)</p><p class='muted'>$(Escape-Html $WinUtilPresetWhy)</p><p><strong>Como aplicarlo:</strong></p>$WinUtilStepsHtml<p class='muted'>Atajo (Admin, sin GUI):</p><pre style=`"background:#f3f1ec;border:1px solid var(--line);border-radius:10px;padding:12px;overflow:auto;`">$(Escape-Html $WinUtilAutoCmd)</pre><ul>" + (
        ($WinUtilRecs | ForEach-Object { "<li>" + (Escape-Html $_) + "</li>" }) -join ""
    ) + "</ul><p class='muted'>PC DASH no aplica tweaks. El informe lee si ya estan aplicados. WinUtil es opcional.</p><p><a href=`"$(Escape-Html $Script:WinUtilRepo)`" target=`"_blank`" rel=`"noopener`">Repo WinUtil</a></p>"

    $Map = @{
        "{{LOGO}}"        = $Script:LogoDataUri
        "{{VERSION}}"     = Escape-Html $Script:Version
        "{{COMPUTER}}"    = Escape-Html $env:COMPUTERNAME
        "{{DATE}}"        = Escape-Html $ScanDate
        "{{USER}}"        = $UserHtml
        "{{WINDOWS}}"     = $WinHtml
        "{{WIN_VER}}"     = Escape-Html $OS.Version
        "{{ACTIVATION}}"  = Escape-Html $WindowsActivation
        "{{UPTIME}}"      = Escape-Html $Uptime
        "{{BOOTDATE}}"    = Escape-Html $BootTimeFormatted
        "{{POWER}}"       = Escape-Html $PowerPlanName
        "{{VIRT}}"        = Escape-Html $Virtualization
        "{{ARCH}}"        = Escape-Html $OS.OSArchitecture
        "{{SCORE}}"       = "$Score"
        "{{SCORE_CSS}}"   = $ScoreCss
        "{{SCORE_LABEL}}" = Escape-Html $ScoreLabel
        "{{NOTES}}"       = $NotesHtml
        "{{BASELINE}}"    = $BaselineHtml
        "{{CPU}}"         = Escape-Html $CPUName
        "{{CPU_MFG}}"     = Escape-Html $CPU.Manufacturer
        "{{CORES}}"       = "$($CPU.NumberOfCores)"
        "{{THREADS}}"     = "$($CPU.NumberOfLogicalProcessors)"
        "{{CPULOAD}}"     = "$CPULoadNum %"
        "{{TEMP}}"        = $TempHtml
        "{{CLOCK_NOW}}"   = Escape-Html (Format-MHz $CPUClockCurrent)
        "{{CLOCK_MAX}}"   = Escape-Html (Format-MHz $CPUClockMax)
        "{{BOOST}}"       = Escape-Html $CPUBoost
        "{{L2}}"          = Escape-Html "$($CPU.L2CacheSize) KB"
        "{{L3}}"          = Escape-Html "$($CPU.L3CacheSize) KB"
        "{{SOCKET}}"      = Escape-Html $CPU.SocketDesignation
        "{{RAM}}"         = $RamHtml
        "{{RAMUSE}}"      = Escape-Html ("{0} GB en uso ({1}%) · {2} GB libre" -f $RAMUsedGB, $RAMUsedPercent, $RAMFreeGB)
        "{{RAM_MODULES}}" = "$($RAM.Count)"
        "{{RAM_CHANNELS}}"= "$RAMChannels"
        "{{RAM_SPD}}"     = Escape-Html "$RAMSPD MT/s"
        "{{RAM_CFG}}"     = Escape-Html "$RAMConfigured MT/s"
        "{{RAM_VOLT}}"    = Escape-Html $RAMVoltage
        "{{RAM_EXPO}}"    = Escape-Html $ExpoStatus
        "{{RAM_ROWS}}"    = $RamModulesHtml
        "{{GPU}}"         = $GpuNameHtml
        "{{GPU_ROWS}}"    = $GpuHtml
        "{{MON_ROWS}}"    = $MonHtml
        "{{BOARD}}"       = Escape-Html $Board.Product
        "{{BOARD_MFG}}"   = Escape-Html $Board.Manufacturer
        "{{BOARD_VER}}"   = Escape-Html $Board.Version
        "{{BOARD_SN}}"    = Escape-Html (Safe-Value $Board.SerialNumber)
        "{{UUID}}"        = Escape-Html (Safe-Value $CSProduct.UUID)
        "{{BIOS}}"        = $BiosHtml
        "{{BIOS_MFG}}"    = Escape-Html $BIOS.Manufacturer
        "{{SECUREBOOT}}"  = Escape-Html $SecureBoot
        "{{TPM}}"         = Escape-Html $TPMStatus
        "{{DEFENDER}}"    = Escape-Html $DefenderStatus
        "{{FIREWALL}}"    = Escape-Html $FirewallStatus
        "{{BITLOCKER}}"   = Escape-Html $BitLockerStatus
        "{{REBOOT}}"      = Escape-Html $RebootRequired
        "{{ETHERNET}}"    = $EthHtml
        "{{DISKS}}"       = $DiskHtml
        "{{VOLUMES}}"     = $VolHtml
        "{{TOPCPU}}"      = $TopCpuHtml
        "{{TOPRAM}}"      = $TopRamHtml
        "{{NET}}"         = $NetHtml
        "{{NET_DOWN}}"    = $NetDownHtml
        "{{STARTUP_SECTION}}" = $StartupSectionHtml
        "{{WINSAT}}"      = $WinSATHtml
        "{{WINUTIL}}"     = $WinUtilHtml
        "{{IG}}"          = Escape-Html $Script:InstagramUrl
        "{{WEB}}"         = Escape-Html $Script:WebsiteUrl
        "{{BRAND_LINK}}"  = $BrandLink
    }

    $Html = @'
<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1"/>
<title>PC DASH - Informe {{COMPUTER}}</title>
<style>
  :root {
    --ink: #1e2a32;
    --muted: #5b6b75;
    --line: #e6ebe8;
    --bg: #f7f4ef;
    --card: #ffffff;
    --accent: #e67a2d;
    --accent-deep: #c45f1a;
  }
  * { box-sizing: border-box; }
  body {
    margin: 0;
    font-family: "Segoe UI", Tahoma, sans-serif;
    color: var(--ink);
    background:
      radial-gradient(1200px 500px at 10% -10%, #ffe3c8 0%, transparent 55%),
      radial-gradient(900px 400px at 100% 0%, #dceee8 0%, transparent 50%),
      var(--bg);
  }
  .wrap { max-width: 920px; margin: 0 auto; padding: 32px 20px 48px; }
  .brand { display: flex; align-items: center; gap: 16px; margin-bottom: 28px; }
  .brand img {
    width: 72px; height: 72px; border-radius: 18px;
    object-fit: cover; box-shadow: 0 8px 24px rgba(228,122,45,.25);
  }
  .brand h1 { margin: 0; font-size: 1.55rem; letter-spacing: .04em; }
  .brand p { margin: 4px 0 0; color: var(--muted); font-size: .95rem; }
  .hero {
    background: var(--card); border: 1px solid var(--line); border-radius: 18px;
    padding: 22px 24px; display: grid; grid-template-columns: 1.2fr .8fr;
    gap: 18px; margin-bottom: 18px;
  }
  .score { font-size: 2.4rem; font-weight: 700; color: {{SCORE_CSS}}; margin: 0; }
  .label { color: var(--muted); font-size: .9rem; text-transform: uppercase; letter-spacing: .08em; }
  .card {
    background: var(--card); border: 1px solid var(--line); border-radius: 16px;
    padding: 18px 20px; margin-bottom: 14px;
  }
  h2 { margin: 0 0 12px; font-size: 1.05rem; color: var(--accent-deep); display: flex; align-items: center; gap: 8px; }
  h2 .ico {
    width: 20px; height: 20px; flex: 0 0 20px;
    stroke: var(--accent); fill: none; stroke-width: 2.2;
    stroke-linecap: round; stroke-linejoin: round;
  }
  table { width: 100%; border-collapse: collapse; font-size: .92rem; }
  th, td { text-align: left; padding: 8px 6px; border-bottom: 1px solid var(--line); vertical-align: top; }
  th { color: var(--muted); font-weight: 600; font-size: .8rem; text-transform: uppercase; letter-spacing: .04em; }
  .grid { display: grid; grid-template-columns: 1fr 1fr; gap: 14px; }
  .kv { display: grid; grid-template-columns: 150px 1fr; gap: 6px 10px; font-size: .95rem; }
  .kv span:first-child { color: var(--muted); }
  .ok { color: #1f7a3f; }
  .muted { color: var(--muted); }
  .brand-estero { color: #e67a2d; font-weight: 700; font-size: inherit; letter-spacing: normal; }
  .brand-software { color: #5b6b75; font-weight: 700; font-size: inherit; letter-spacing: normal; }
  a.brand-link { text-decoration: none; }
  a.brand-link:hover { text-decoration: underline; }
  a.brand-link:hover .brand-estero,
  a.brand-link:hover .brand-software { text-decoration: underline; }
  footer { margin-top: 28px; text-align: center; color: var(--muted); font-size: .88rem; }
  footer a { color: var(--accent-deep); text-decoration: none; }
  @media (max-width: 720px) {
    .hero, .grid { grid-template-columns: 1fr; }
    .kv { grid-template-columns: 1fr; }
  }
  @media print { body { background: #fff; } .wrap { padding: 0; } }
</style>
</head>
<body>
  <div class="wrap">
    <div class="brand">
      <a href="{{WEB}}" target="_blank" rel="noopener"><img src="{{LOGO}}" alt="Estero Software"/></a>
      <div>
        <h1>PC DASH</h1>
        <p>Informe tecnico · Impulsado por {{BRAND_LINK}} · v{{VERSION}}</p>
      </div>
    </div>

    <div class="hero">
      <div>
        <div class="label">Equipo</div>
        <h2 style="color:var(--ink);font-size:1.35rem;margin:4px 0 8px;">{{COMPUTER}}</h2>
        <div class="kv">
          <span>Fecha</span><span>{{DATE}}</span>
          <span>Usuario</span><span>{{USER}}</span>
          <span>Windows</span><span>{{WINDOWS}}</span>
          <span>Activacion</span><span>{{ACTIVATION}}</span>
          <span>Arquitectura</span><span>{{ARCH}}</span>
        </div>
      </div>
      <div>
        <div class="label">Salud del sistema</div>
        <p class="score">{{SCORE}}<span style="font-size:1rem;color:var(--muted);"> / 100</span></p>
        <div style="font-weight:700;color:{{SCORE_CSS}};">{{SCORE_LABEL}}</div>
      </div>
    </div>

    <div class="grid">
      <div class="card"><h2><svg class="ico" viewBox="0 0 24 24"><circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/></svg>Para llegar a 100</h2>{{NOTES}}</div>
      <div class="card"><h2><svg class="ico" viewBox="0 0 24 24"><path d="M4 7h11M4 12h16M4 17h8"/><path d="M18 4v6M15 7h6"/></svg>Vs baseline anterior</h2>{{BASELINE}}</div>
    </div>

    <div class="card">
      <h2><svg class="ico" viewBox="0 0 24 24"><rect x="3" y="4" width="18" height="14" rx="2"/><path d="M8 20h8M12 18v2"/></svg>Sistema</h2>
      <div class="kv">
        <span>Windows</span><span>{{WINDOWS}}</span>
        <span>Version</span><span>{{WIN_VER}}</span>
        <span>Arquitectura</span><span>{{ARCH}}</span>
        <span>Activacion</span><span>{{ACTIVATION}}</span>
        <span>Uptime</span><span>{{UPTIME}}</span>
        <span>Fecha arranque</span><span>{{BOOTDATE}}</span>
        <span>Plan energia</span><span>{{POWER}}</span>
        <span>Virtualizacion</span><span>{{VIRT}}</span>
        <span>Reinicio pendiente</span><span>{{REBOOT}}</span>
      </div>
    </div>

    <div class="card">
      <h2><svg class="ico" viewBox="0 0 24 24"><rect x="5" y="5" width="14" height="14" rx="2"/><path d="M9 9h6v6H9zM12 2v3M12 19v3M2 12h3M19 12h3"/></svg>Procesador</h2>
      <div class="kv">
        <span>Modelo</span><span>{{CPU}}</span>
        <span>Fabricante</span><span>{{CPU_MFG}}</span>
        <span>Nucleos</span><span>{{CORES}}</span>
        <span>Hilos</span><span>{{THREADS}}</span>
        <span>Uso actual</span><span>{{CPULOAD}}</span>
        <span>Temperatura</span><span>{{TEMP}}</span>
        <span>Clock actual</span><span>{{CLOCK_NOW}}</span>
        <span>Clock max</span><span>{{CLOCK_MAX}}</span>
        <span>Boost teorico</span><span>{{BOOST}}</span>
        <span>Cache L2</span><span>{{L2}}</span>
        <span>Cache L3</span><span>{{L3}}</span>
        <span>Socket</span><span>{{SOCKET}}</span>
      </div>
    </div>

    <div class="card">
      <h2><svg class="ico" viewBox="0 0 24 24"><rect x="3" y="7" width="18" height="10" rx="2"/><path d="M7 10v4M11 10v4M15 10v4M21 10v4"/></svg>Memoria RAM / EXPO</h2>
      <div class="kv">
        <span>Total</span><span>{{RAM}}</span>
        <span>Uso</span><span>{{RAMUSE}}</span>
        <span>Modulos</span><span>{{RAM_MODULES}}</span>
        <span>Canales</span><span>{{RAM_CHANNELS}}</span>
        <span>Velocidad SPD</span><span>{{RAM_SPD}}</span>
        <span>Configurada</span><span>{{RAM_CFG}}</span>
        <span>Voltaje</span><span>{{RAM_VOLT}}</span>
        <span>EXPO</span><span>{{RAM_EXPO}}</span>
      </div>
      <h2 style="margin-top:18px;"><svg class="ico" viewBox="0 0 24 24"><path d="M4 7h16M4 12h16M4 17h10"/></svg>Modulos</h2>
      <table>
        <thead><tr><th>#</th><th>Fabricante</th><th>Modelo</th><th>Capacidad</th><th>SPD</th><th>Configurada</th><th>Banco</th><th>Slot</th></tr></thead>
        <tbody>{{RAM_ROWS}}</tbody>
      </table>
    </div>

    <div class="card">
      <h2><svg class="ico" viewBox="0 0 24 24"><rect x="3" y="6" width="18" height="12" rx="2"/><path d="M8 10h8M8 14h5"/></svg>Placa madre / BIOS</h2>
      <div class="kv">
        <span>Fabricante</span><span>{{BOARD_MFG}}</span>
        <span>Modelo</span><span>{{BOARD}}</span>
        <span>Version</span><span>{{BOARD_VER}}</span>
        <span>Serial</span><span>{{BOARD_SN}}</span>
        <span>UUID</span><span>{{UUID}}</span>
        <span>Socket</span><span>{{SOCKET}}</span>
        <span>BIOS</span><span>{{BIOS_MFG}}</span>
        <span>BIOS version</span><span>{{BIOS}}</span>
      </div>
    </div>

    <div class="card">
      <h2><svg class="ico" viewBox="0 0 24 24"><rect x="3" y="5" width="18" height="12" rx="2"/><path d="M8 21h8"/></svg>Graficos</h2>
      <table>
        <thead><tr><th>GPU</th><th>Driver</th><th>Fecha</th><th>Memoria</th><th>Resolucion</th><th>Estado</th></tr></thead>
        <tbody>{{GPU_ROWS}}</tbody>
      </table>
      <h2 style="margin-top:18px;"><svg class="ico" viewBox="0 0 24 24"><rect x="2" y="4" width="20" height="14" rx="2"/><path d="M8 20h8"/></svg>Monitores</h2>
      <table>
        <thead><tr><th>#</th><th>Pantalla</th><th>Resolucion</th><th>Principal</th></tr></thead>
        <tbody>{{MON_ROWS}}</tbody>
      </table>
    </div>

    <div class="card">
      <h2><svg class="ico" viewBox="0 0 24 24"><path d="M12 3l8 4v5c0 5-3.5 8.5-8 10-4.5-1.5-8-5-8-10V7l8-4z"/></svg>Seguridad</h2>
      <div class="kv">
        <span>Secure Boot</span><span>{{SECUREBOOT}}</span>
        <span>TPM</span><span>{{TPM}}</span>
        <span>Defender</span><span>{{DEFENDER}}</span>
        <span>Firewall</span><span>{{FIREWALL}}</span>
        <span>BitLocker C:</span><span>{{BITLOCKER}}</span>
      </div>
    </div>

    <div class="card">
      <h2><svg class="ico" viewBox="0 0 24 24"><rect x="3" y="6" width="18" height="12" rx="2"/><path d="M7 10h.01M12 10h.01M17 10h.01M7 14h10"/></svg>Almacenamiento</h2>
      <table>
        <thead><tr><th>Disco</th><th>Capacidad</th><th>Interfaz</th><th>Tipo</th><th>Salud</th><th>Serial</th></tr></thead>
        <tbody>{{DISKS}}</tbody>
      </table>
      <h2 style="margin-top:18px;"><svg class="ico" viewBox="0 0 24 24"><path d="M3 7h7l2 2h9v9a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7z"/></svg>Particiones</h2>
      <table>
        <thead><tr><th>Unidad</th><th>Nombre</th><th>FS</th><th>Capacidad</th><th>Libre</th><th>Usado</th></tr></thead>
        <tbody>{{VOLUMES}}</tbody>
      </table>
    </div>

    <div class="grid">
      <div class="card">
        <h2><svg class="ico" viewBox="0 0 24 24"><path d="M4 14h4v6H4zM10 9h4v11h-4zM16 4h4v16h-4z"/></svg>Top 5 CPU</h2>
        <table>
          <thead><tr><th>Proceso</th><th>PID</th><th>CPU</th><th>RAM</th></tr></thead>
          <tbody>{{TOPCPU}}</tbody>
        </table>
      </div>
      <div class="card">
        <h2><svg class="ico" viewBox="0 0 24 24"><rect x="3" y="7" width="18" height="10" rx="2"/><path d="M7 10v4M11 10v4M15 10v4M21 10v4"/></svg>Top 5 RAM</h2>
        <table>
          <thead><tr><th>Proceso</th><th>PID</th><th>RAM</th><th>CPU</th></tr></thead>
          <tbody>{{TOPRAM}}</tbody>
        </table>
      </div>
    </div>

    <div class="card">
      <h2><svg class="ico" viewBox="0 0 24 24"><path d="M5 12h14M12 5l7 7-7 7"/><circle cx="5" cy="12" r="2"/></svg>Red</h2>
      <div class="kv" style="margin-bottom:12px;">
        <span>Ethernet (link)</span><span>{{ETHERNET}}</span>
      </div>
      <table>
        <thead><tr><th>Nombre</th><th>Estado</th><th>Descripcion</th><th>Velocidad</th><th>IPv4</th><th>MAC</th></tr></thead>
        <tbody>{{NET}}</tbody>
      </table>
      <h2 style="margin-top:18px;">Adaptadores inactivos</h2>
      <table>
        <thead><tr><th>Nombre</th><th>Descripcion</th></tr></thead>
        <tbody>{{NET_DOWN}}</tbody>
      </table>
    </div>

    {{STARTUP_SECTION}}

    <div class="card">
      <h2><svg class="ico" viewBox="0 0 24 24"><path d="M4 19V5M4 19h16M8 15l3-4 3 2 4-6"/></svg>WinSAT (ultimo assessment)</h2>
      {{WINSAT}}
    </div>

    <div class="card">
      <h2><svg class="ico" viewBox="0 0 24 24"><path d="M12 3l2 6h6l-5 4 2 6-5-4-5 4 2-6-5-4h6z"/></svg>Optimizacion opcional (WinUtil)</h2>
      {{WINUTIL}}
    </div>

    <footer>
      <p>Impulsado por {{BRAND_LINK}}</p>
      <p><a href="{{WEB}}">esterosoft.vercel.app</a> · <a href="{{IG}}">instagram.com/estero.soft</a></p>
      <p>Informe de solo lectura - PC DASH no modifica el sistema.</p>
    </footer>
  </div>
</body>
</html>
'@

    foreach ($Key in $Map.Keys) {
        $Html = $Html.Replace($Key, [string]$Map[$Key])
    }

    Set-Content -Path $HtmlPath -Value $Html -Encoding UTF8
    if (-not $Script:Json) {
        Write-Host ""
        Write-Host "  Informe guardado en:" -ForegroundColor Green
        Write-Host "  $HtmlPath" -ForegroundColor White
        Write-Host "  (carpeta actual: $ExportDir)" -ForegroundColor DarkGray
        Write-Host ""
        try { Invoke-Item -LiteralPath $HtmlPath } catch {
            try { Start-Process $HtmlPath } catch {}
        }
    }
}

# ================================================================
# PUENTE WINUTIL (opcional, interactivo — no aplica tweaks)
# ================================================================

if ($Script:ConsoleUI -and -not $Script:NoWinUtilPrompt) {
    Write-Host ""
    Write-Host "  ── Optimizacion opcional (WinUtil) ──────────────────────────" -ForegroundColor DarkCyan
    Write-Host "  $WinUtilDetectNote" -ForegroundColor $(if ($WinUtilPresetAlreadyApplied) { "Green" } else { "DarkGray" })
    Write-Host "  Preset sugerido: $WinUtilPreset" -ForegroundColor Cyan
    if ($WinUtilPresetAlreadyApplied) {
        Write-Host "  Este preset ya se detecta aplicado. Abrir WinUtil queda opcional." -ForegroundColor Green
    }
    else {
        Write-Host "  En la GUI: Tweaks > boton $WinUtilPreset > Run Tweaks" -ForegroundColor White
    }
    Write-Host "  PC DASH no modifica el sistema. WinUtil es externo y requiere admin." -ForegroundColor DarkGray
    Write-Host ""
    Write-Host "  [S] Abrir WinUtil (GUI) como Administrador" -ForegroundColor White
    Write-Host "  [A] Aplicar preset $WinUtilPreset automatico (sin GUI)" -ForegroundColor White
    Write-Host "  [N] Salir sin abrir" -ForegroundColor DarkGray
    Write-Host ""

    $Answer = $null
    try {
        $Answer = Read-Host "  Opcion (S/A/N)"
    }
    catch {
        $Answer = "N"
    }

    if ($Answer -match '^(A|a)$') {
        Write-Host ""
        Write-Host "  Aplicando preset $WinUtilPreset via WinUtil (UAC)..." -ForegroundColor Yellow
        Write-Host "  Recorda: Minimal no incluye restore point automatico; conviene crearlo antes." -ForegroundColor DarkGray
        $Launch = @"
`$Host.UI.RawUI.WindowTitle = 'WinUtil · Preset $WinUtilPreset'
Write-Host 'PC DASH -> aplicando preset $WinUtilPreset' -ForegroundColor Cyan
Write-Host 'Si podes, crea un punto de restauracion antes.' -ForegroundColor Yellow
Write-Host ''
$WinUtilAutoCmd
"@
        $Encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($Launch))
        try {
            Start-Process -FilePath "powershell.exe" -Verb RunAs -ArgumentList @(
                "-NoProfile", "-ExecutionPolicy", "Bypass", "-NoExit", "-EncodedCommand", $Encoded
            ) | Out-Null
            Write-Host "  Solicitado. Si cancelaste UAC, corre en Admin:" -ForegroundColor DarkGray
            Write-Host "  $WinUtilAutoCmd" -ForegroundColor White
        }
        catch {
            Write-Host "  No se pudo elevar. En PowerShell Admin:" -ForegroundColor Yellow
            Write-Host "  $WinUtilAutoCmd" -ForegroundColor White
        }
    }
    elseif ($Answer -match '^(S|s|Y|y|Si|SI|si)$') {
        Write-Host ""
        Write-Host "  Abriendo WinUtil (UAC)..." -ForegroundColor Yellow
        Write-Host "  Despues: Tweaks > $WinUtilPreset > Run Tweaks" -ForegroundColor Cyan
        $StepsText = ($WinUtilSteps | ForEach-Object { "Write-Host '$_' -ForegroundColor White" }) -join "`n"
        $Launch = @"
`$Host.UI.RawUI.WindowTitle = 'WinUtil · Chris Titus Tech'
Write-Host 'PC DASH sugiere preset: $WinUtilPreset' -ForegroundColor Cyan
Write-Host 'Pasos:' -ForegroundColor Yellow
$StepsText
Write-Host ''
Write-Host 'Abriendo WinUtil...' -ForegroundColor DarkCyan
irm $($Script:WinUtilUrl) | iex
"@
        $Encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($Launch))
        try {
            Start-Process -FilePath "powershell.exe" -Verb RunAs -ArgumentList @(
                "-NoProfile", "-ExecutionPolicy", "Bypass", "-NoExit", "-EncodedCommand", $Encoded
            ) | Out-Null
            Write-Host "  WinUtil solicitado. Si cancelaste el UAC, corre manualmente:" -ForegroundColor DarkGray
            Write-Host "  irm $($Script:WinUtilUrl) | iex" -ForegroundColor White
            Write-Host "  Luego: Tweaks > $WinUtilPreset > Run Tweaks" -ForegroundColor Cyan
        }
        catch {
            Write-Host "  No se pudo elevar. Ejecuta en PowerShell Admin:" -ForegroundColor Yellow
            Write-Host "  irm $($Script:WinUtilUrl) | iex" -ForegroundColor White
        }
    }
    else {
        Write-Host "  OK — sin WinUtil. Cuando quieras:" -ForegroundColor DarkGray
        Write-Host "  irm $($Script:WinUtilUrl) | iex" -ForegroundColor White
        Write-Host "  o atajo: $WinUtilAutoCmd" -ForegroundColor DarkCyan
    }
    Write-Host ""
}
