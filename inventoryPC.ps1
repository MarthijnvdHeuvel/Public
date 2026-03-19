#requires -Version 5.1

param(
    [string]$OutputPath = "$PSScriptRoot\ComputerRapport.html"
)

function Convert-ToSafeDateString {
    param(
        [Parameter(ValueFromPipeline = $true)]
        $Value
    )

    process {
        if ($null -eq $Value -or [string]::IsNullOrWhiteSpace("$Value")) {
            return "Onbekend"
        }

        try {
            if ($Value -is [datetime]) {
                return $Value.ToString("yyyy-MM-dd HH:mm:ss")
            }

            $stringValue = [string]$Value

            # WMI/CIM DMTF datumformaat
            if ($stringValue -match '^\d{14}\.\d{6}[\+\-]\d{3}$') {
                return [Management.ManagementDateTimeConverter]::ToDateTime($stringValue).ToString("yyyy-MM-dd HH:mm:ss")
            }

            # Normale datumstring
            $parsed = [datetime]::Parse($stringValue)
            return $parsed.ToString("yyyy-MM-dd HH:mm:ss")
        }
        catch {
            return $stringValue
        }
    }
}

function Get-InstalledSoftware {
    $paths = @(
        "HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*",
        "HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*",
        "HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*"
    )

    $software = foreach ($path in $paths) {
        Get-ItemProperty $path -ErrorAction SilentlyContinue | Where-Object {
            $_.DisplayName -and $_.DisplayName.Trim() -ne ""
        } | Select-Object @{
                Name = 'Naam'
                Expression = { $_.DisplayName }
            }, @{
                Name = 'Versie'
                Expression = { $_.DisplayVersion }
            }, @{
                Name = 'Uitgever'
                Expression = { $_.Publisher }
            }, @{
                Name = 'Installatiedatum'
                Expression = {
                    if ($_.InstallDate -match '^\d{8}$') {
                        try {
                            [datetime]::ParseExact($_.InstallDate, 'yyyyMMdd', $null).ToString('yyyy-MM-dd')
                        }
                        catch {
                            $_.InstallDate
                        }
                    }
                    else {
                        $_.InstallDate
                    }
                }
            }
    }

    $software | Sort-Object Naam -Unique
}

function Get-BitLockerStatus {
    if (Get-Command Get-BitLockerVolume -ErrorAction SilentlyContinue) {
        try {
            Get-BitLockerVolume | Select-Object `
                MountPoint,
                VolumeType,
                ProtectionStatus,
                EncryptionMethod,
                LockStatus,
                @{
                    Name = 'BitLockerIngeschakeld'
                    Expression = {
                        if ($_.ProtectionStatus -eq 'On' -or $_.ProtectionStatus -eq 1) { 'Ja' } else { 'Nee' }
                    }
                }
        }
        catch {
            [PSCustomObject]@{
                MountPoint            = 'Onbekend'
                VolumeType            = 'Onbekend'
                ProtectionStatus      = 'Fout bij uitlezen'
                EncryptionMethod      = $_.Exception.Message
                LockStatus            = 'Onbekend'
                BitLockerIngeschakeld = 'Onbekend'
            }
        }
    }
    else {
        [PSCustomObject]@{
            MountPoint            = 'Onbekend'
            VolumeType            = 'Onbekend'
            ProtectionStatus      = 'Get-BitLockerVolume niet beschikbaar'
            EncryptionMethod      = 'Onbekend'
            LockStatus            = 'Onbekend'
            BitLockerIngeschakeld = 'Onbekend'
        }
    }
}

function Get-WindowsUpdates {
    try {
        Get-HotFix |
            Select-Object HotFixID, Description, InstalledBy, InstalledOn |
            Sort-Object InstalledOn -Descending
    }
    catch {
        [PSCustomObject]@{
            HotFixID     = 'Niet beschikbaar'
            Description  = $_.Exception.Message
            InstalledBy  = ''
            InstalledOn  = ''
        }
    }
}

function Get-DsRegStatus {
    $result = [ordered]@{
        AzureAdJoined      = "Onbekend"
        DomainJoined       = "Onbekend"
        EnterpriseJoined   = "Onbekend"
        DeviceId           = "Onbekend"
        TenantName         = "Onbekend"
        MdmUrl             = "Onbekend"
    }

    $dsreg = Get-Command dsregcmd.exe -ErrorAction SilentlyContinue
    if (-not $dsreg) {
        return [PSCustomObject]$result
    }

    try {
        $output = & dsregcmd.exe /status 2>$null
        foreach ($line in $output) {
            if ($line -match '^\s*AzureAdJoined\s*:\s*(.+)$')    { $result.AzureAdJoined = $matches[1].Trim() }
            elseif ($line -match '^\s*DomainJoined\s*:\s*(.+)$') { $result.DomainJoined = $matches[1].Trim() }
            elseif ($line -match '^\s*EnterpriseJoined\s*:\s*(.+)$') { $result.EnterpriseJoined = $matches[1].Trim() }
            elseif ($line -match '^\s*DeviceId\s*:\s*(.+)$')      { $result.DeviceId = $matches[1].Trim() }
            elseif ($line -match '^\s*TenantName\s*:\s*(.+)$')    { $result.TenantName = $matches[1].Trim() }
            elseif ($line -match '^\s*MdmUrl\s*:\s*(.+)$')        { $result.MdmUrl = $matches[1].Trim() }
        }
    }
    catch {
        # laat default waarden staan
    }

    [PSCustomObject]$result
}

function Test-IntuneReadiness {
    param(
        [Parameter(Mandatory)]
        $OsObject,
        [Parameter(Mandatory)]
        $ComputerSystem,
        [Parameter(Mandatory)]
        $BitLockerInfo,
        [Parameter(Mandatory)]
        $DsRegStatus
    )

    $checks = New-Object System.Collections.Generic.List[object]
    $issues = New-Object System.Collections.Generic.List[string]

    $caption = [string]$OsObject.Caption
    $build = 0
    [void][int]::TryParse([string]$OsObject.BuildNumber, [ref]$build)

    $isWindowsClient = $OsObject.ProductType -eq 1
    $isSupportedEdition = $caption -notmatch 'Home' -and $caption -match 'Windows'
    $isServer = $caption -match 'Server'
    $isSupportedBuild = $build -ge 19041   # Windows 10 2004+ / Windows 11 ruim voldoende
    $is64Bit = [string]$OsObject.OSArchitecture -match '64'
    $isDomainOrAadReady = ($DsRegStatus.AzureAdJoined -eq 'YES' -or $DsRegStatus.DomainJoined -eq 'YES' -or $DsRegStatus.AzureAdJoined -eq 'Yes' -or $DsRegStatus.DomainJoined -eq 'Yes')

    try {
        $tpm = Get-Tpm -ErrorAction Stop
    }
    catch {
        $tpm = $null
    }

    $tpmPresent = $false
    $tpmReady = $false
    if ($tpm) {
        $tpmPresent = [bool]$tpm.TpmPresent
        $tpmReady = [bool]$tpm.TpmReady
    }

    $secureBootState = "Onbekend"
    try {
        $sb = Confirm-SecureBootUEFI -ErrorAction Stop
        $secureBootState = if ($sb) { "Ja" } else { "Nee" }
    }
    catch {
        $secureBootState = "Niet ondersteund / onbekend"
    }

    $bitLockerEnabled = $false
    if ($BitLockerInfo) {
        $bitLockerEnabled = @($BitLockerInfo | Where-Object { $_.BitLockerIngeschakeld -eq 'Ja' }).Count -gt 0
    }

    $checks.Add([PSCustomObject]@{
        Controle = "Windows client OS"
        Status   = if ($isWindowsClient -and -not $isServer) { "OK" } else { "Niet OK" }
        Details  = $caption
    })

    if (-not ($isWindowsClient -and -not $isServer)) {
        $issues.Add("Installeer een ondersteunde Windows client-editie (Windows 10/11 Pro, Enterprise of Education). Windows Server en Windows Home zijn niet geschikt voor standaard Intune-enrollment.")
    }

    $checks.Add([PSCustomObject]@{
        Controle = "Ondersteunde Windows-editie"
        Status   = if ($isSupportedEdition) { "OK" } else { "Niet OK" }
        Details  = $caption
    })

    if (-not $isSupportedEdition) {
        $issues.Add("Upgrade de editie naar Windows Pro, Enterprise of Education. Windows Home ondersteunt geen volwaardige Intune-enrollment zoals vereist in bedrijfsomgevingen.")
    }

    $checks.Add([PSCustomObject]@{
        Controle = "OS build ondersteund"
        Status   = if ($isSupportedBuild) { "OK" } else { "Niet OK" }
        Details  = "Build $build"
    })

    if (-not $isSupportedBuild) {
        $issues.Add("Voer Windows Update uit naar een recent ondersteunde Windows 10/11 build voordat je Intune-enrollment start.")
    }

    $checks.Add([PSCustomObject]@{
        Controle = "64-bit besturingssysteem"
        Status   = if ($is64Bit) { "OK" } else { "Waarschuwing" }
        Details  = [string]$OsObject.OSArchitecture
    })

    if (-not $is64Bit) {
        $issues.Add("Gebruik bij voorkeur een 64-bit Windows-installatie. Sommige moderne beheer- en beveiligingsfuncties werken daar beter mee.")
    }

    $checks.Add([PSCustomObject]@{
        Controle = "TPM aanwezig"
        Status   = if ($tpmPresent) { "OK" } else { "Waarschuwing" }
        Details  = if ($tpm) { "Aanwezig: $($tpm.TpmPresent), Gereed: $($tpm.TpmReady)" } else { "Niet uitleesbaar" }
    })

    if (-not $tpmPresent) {
        $issues.Add("Schakel TPM 2.0 in via BIOS/UEFI als je compliance, Windows Hello for Business en sterkere beveiliging wilt gebruiken.")
    }

    $checks.Add([PSCustomObject]@{
        Controle = "TPM gereed"
        Status   = if ($tpmReady) { "OK" } elseif ($tpmPresent) { "Waarschuwing" } else { "Waarschuwing" }
        Details  = if ($tpm) { "$($tpm.TpmReady)" } else { "Niet uitleesbaar" }
    })

    if ($tpmPresent -and -not $tpmReady) {
        $issues.Add("Initialiseer of herstel de TPM in BIOS/UEFI of via Windows-beveiliging zodat deze gereed is voor device trust en encryptie.")
    }

    $checks.Add([PSCustomObject]@{
        Controle = "Secure Boot"
        Status   = if ($secureBootState -eq "Ja") { "OK" } else { "Waarschuwing" }
        Details  = $secureBootState
    })

    if ($secureBootState -eq "Nee") {
        $issues.Add("Schakel Secure Boot in via BIOS/UEFI voor betere compatibiliteit met moderne beveiligings- en compliance-eisen.")
    }

    $checks.Add([PSCustomObject]@{
        Controle = "BitLocker"
        Status   = if ($bitLockerEnabled) { "OK" } else { "Waarschuwing" }
        Details  = if ($bitLockerEnabled) { "Ingeschakeld" } else { "Niet ingeschakeld" }
    })

    if (-not $bitLockerEnabled) {
        $issues.Add("Schakel BitLocker in op het OS-volume. Dat is niet altijd verplicht voor enrollment, maar vaak wel gewenst of vereist door compliancebeleid.")
    }

    $checks.Add([PSCustomObject]@{
        Controle = "Join-status voor organisatie"
        Status   = if ($isDomainOrAadReady) { "OK" } else { "Waarschuwing" }
        Details  = "AzureAdJoined=$($DsRegStatus.AzureAdJoined); DomainJoined=$($DsRegStatus.DomainJoined)"
    })

    if (-not $isDomainOrAadReady) {
        $issues.Add("Koppel het apparaat aan Microsoft Entra ID (Azure AD) of aan het on-premises domein, afhankelijk van jullie enrollmentmethode. Voor handmatige Intune-enrollment kan ook een werk- of schoolaccount worden toegevoegd via Instellingen > Accounts > Toegang tot werk of school.")
    }

    $checks.Add([PSCustomObject]@{
        Controle = "MDM URL gevonden"
        Status   = if ($DsRegStatus.MdmUrl -and $DsRegStatus.MdmUrl -ne "Onbekend" -and $DsRegStatus.MdmUrl -ne "") { "OK" } else { "Waarschuwing" }
        Details  = $DsRegStatus.MdmUrl
    })

    if ($DsRegStatus.MdmUrl -eq "Onbekend" -or [string]::IsNullOrWhiteSpace([string]$DsRegStatus.MdmUrl)) {
        $issues.Add("Controleer in Microsoft Entra ID of MDM auto-enrollment voor Intune is ingeschakeld en of de gebruiker een geldige Intune-licentie heeft.")
    }

    $overallSuitable = $isWindowsClient -and -not $isServer -and $isSupportedEdition -and $isSupportedBuild

    $summaryText = if ($overallSuitable) {
        "Ja, deze computer is in principe geschikt voor Intune-enrollment."
    }
    else {
        "Nee, deze computer is op dit moment niet geschikt voor Intune-enrollment."
    }

    $solutionText = if ($issues.Count -gt 0) {
        ($issues | Select-Object -Unique) -join " "
    }
    else {
        "Geen directe blokkades gevonden. Controleer nog wel of de gebruiker een Intune-licentie heeft en of auto-enrollment in Entra ID correct is geconfigureerd."
    }

    return [PSCustomObject]@{
        Checks       = $checks
        Suitable     = $summaryText
        Remediation  = $solutionText
    }
}

function New-HtmlTable {
    param(
        [Parameter(Mandatory)]
        $Data,
        [Parameter(Mandatory)]
        [string]$Title
    )

    if (-not $Data) {
        return "<h2>$Title</h2><p>Geen gegevens beschikbaar.</p>"
    }

    $fragment = $Data | ConvertTo-Html -Fragment
    return "<h2>$Title</h2>`n$fragment"
}

# Systeeminformatie ophalen
$computerSystem = Get-CimInstance Win32_ComputerSystem
$bios = Get-CimInstance Win32_BIOS
$os = Get-CimInstance Win32_OperatingSystem
$processor = Get-CimInstance Win32_Processor | Select-Object -First 1
$memoryModules = Get-CimInstance Win32_PhysicalMemory
$disks = Get-CimInstance Win32_LogicalDisk -Filter "DriveType=3"
$networkAdapters = Get-CimInstance Win32_NetworkAdapterConfiguration | Where-Object { $_.IPEnabled -eq $true }

$totalMemoryGB = [math]::Round((($memoryModules | Measure-Object -Property Capacity -Sum).Sum / 1GB), 2)

$specs = @(
    [PSCustomObject]@{ Eigenschap = 'Computernaam'; Waarde = $env:COMPUTERNAME }
    [PSCustomObject]@{ Eigenschap = 'Fabrikant'; Waarde = $computerSystem.Manufacturer }
    [PSCustomObject]@{ Eigenschap = 'Model'; Waarde = $computerSystem.Model }
    [PSCustomObject]@{ Eigenschap = 'Serienummer'; Waarde = $bios.SerialNumber }
    [PSCustomObject]@{ Eigenschap = 'Processor'; Waarde = $processor.Name }
    [PSCustomObject]@{ Eigenschap = 'Aantal cores'; Waarde = $processor.NumberOfCores }
    [PSCustomObject]@{ Eigenschap = 'Aantal logische processors'; Waarde = $processor.NumberOfLogicalProcessors }
    [PSCustomObject]@{ Eigenschap = 'RAM totaal (GB)'; Waarde = $totalMemoryGB }
)

$osInfo = @(
    [PSCustomObject]@{ Eigenschap = 'Besturingssysteem'; Waarde = $os.Caption }
    [PSCustomObject]@{ Eigenschap = 'Versie'; Waarde = $os.Version }
    [PSCustomObject]@{ Eigenschap = 'Buildnummer'; Waarde = $os.BuildNumber }
    [PSCustomObject]@{ Eigenschap = 'Architectuur'; Waarde = $os.OSArchitecture }
    [PSCustomObject]@{ Eigenschap = 'Installatiedatum'; Waarde = (Convert-ToSafeDateString $os.InstallDate) }
    [PSCustomObject]@{ Eigenschap = 'Laatste opstart'; Waarde = (Convert-ToSafeDateString $os.LastBootUpTime) }
)

$diskInfo = $disks | Select-Object `
    DeviceID,
    VolumeName,
    @{
        Name = 'GrootteGB'
        Expression = { [math]::Round($_.Size / 1GB, 2) }
    },
    @{
        Name = 'VrijGB'
        Expression = { [math]::Round($_.FreeSpace / 1GB, 2) }
    }

$networkInfo = $networkAdapters | ForEach-Object {
    [PSCustomObject]@{
        Beschrijving = $_.Description
        IPAdres      = ($_.IPAddress -join ', ')
        MACAdres     = $_.MACAddress
        Gateway      = ($_.DefaultIPGateway -join ', ')
        DHCP         = $_.DHCPEnabled
    }
}

$installedSoftware = Get-InstalledSoftware
$bitLockerInfo = Get-BitLockerStatus
$windowsUpdates = Get-WindowsUpdates
$dsRegStatus = Get-DsRegStatus
$intuneReadiness = Test-IntuneReadiness -OsObject $os -ComputerSystem $computerSystem -BitLockerInfo $bitLockerInfo -DsRegStatus $dsRegStatus

$intuneSummary = @(
    [PSCustomObject]@{ Onderdeel = 'Geschikt voor Intune enrollment'; Waarde = $intuneReadiness.Suitable }
    [PSCustomObject]@{ Onderdeel = 'Oplossing / aandachtspunten'; Waarde = $intuneReadiness.Remediation }
)

$style = @"
<style>
body {
    font-family: Arial, sans-serif;
    margin: 20px;
    color: #222;
    background-color: #f7f7f7;
}
h1 {
    color: #1f4e79;
}
h2 {
    margin-top: 30px;
    color: #2f75b5;
    border-bottom: 2px solid #d9e2f3;
    padding-bottom: 5px;
}
table {
    border-collapse: collapse;
    width: 100%;
    background: #fff;
    margin-top: 10px;
}
th, td {
    border: 1px solid #ccc;
    padding: 8px;
    text-align: left;
    vertical-align: top;
    font-size: 13px;
}
th {
    background-color: #ddebf7;
}
tr:nth-child(even) {
    background-color: #f9f9f9;
}
.meta {
    margin-bottom: 20px;
    padding: 10px;
    background: #fff;
    border: 1px solid #ccc;
}
.status-ok {
    color: #107c10;
    font-weight: bold;
}
.status-bad {
    color: #c50f1f;
    font-weight: bold;
}
</style>
"@

$enrollmentClass = if ($intuneReadiness.Suitable -like "Ja*") { "status-ok" } else { "status-bad" }

$header = @"
<h1>Computer Rapport</h1>
<div class='meta'>
    <strong>Gegenereerd op:</strong> $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')<br>
    <strong>Gebruiker:</strong> $env:USERNAME<br>
    <strong>Computer:</strong> $env:COMPUTERNAME
</div>
<div class='meta'>
    <strong>Intune conclusie:</strong> <span class='$enrollmentClass'>$($intuneReadiness.Suitable)</span><br>
    <strong>Oplossing / aandachtspunten:</strong> $($intuneReadiness.Remediation)
</div>
"@

$html = ConvertTo-Html -Head $style -Title "Computer Rapport" -Body @(
    $header
    (New-HtmlTable -Data $specs -Title "Systeemspecificaties")
    (New-HtmlTable -Data $osInfo -Title "Besturingssysteem")
    (New-HtmlTable -Data $diskInfo -Title "Schijven")
    (New-HtmlTable -Data $networkInfo -Title "Netwerk")
    (New-HtmlTable -Data $bitLockerInfo -Title "BitLocker status")
    (New-HtmlTable -Data $windowsUpdates -Title "Windows Updates")
    (New-HtmlTable -Data $installedSoftware -Title "Geïnstalleerde software")
    (New-HtmlTable -Data @($dsRegStatus) -Title "Entra / Device registration status")
    (New-HtmlTable -Data $intuneReadiness.Checks -Title "Intune readiness controles")
    (New-HtmlTable -Data $intuneSummary -Title "Eindconclusie Intune enrollment")
)

$html | Out-File -FilePath $OutputPath -Encoding UTF8

Write-Host "Rapport opgeslagen als: $OutputPath" -ForegroundColor Green