# MonitorSync.ps1
# Surveille SyncDTW.ps1 et le relance automatiquement s'il s'arrete
# Lancer: Start-Process powershell -ArgumentList "-File U:\GromecOutlook\MonitorSync.ps1" -WindowStyle Hidden
# Ou en tache planifiee Windows (au demarrage)

$syncScript = "U:\GromecOutlook\SyncDTW.ps1"
$logFile = "U:\GromecOutlook\MonitorSync.log"
$checkInterval = 60  # secondes

function Write-MonitorLog($msg) {
    $line = "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') $msg"
    Write-Host $line
    try { Add-Content -Path $logFile -Value $line -ErrorAction SilentlyContinue } catch {}
}

function Is-SyncRunning {
    # Source de verite : le verrou (mutex) que SyncDTW.ps1 detient tant qu'il tourne.
    # La ligne de commande seule donnait des faux positifs (ex: console -NoExit
    # restee ouverte apres l'arret du script).
    $m = $null
    try {
        if ([System.Threading.Mutex]::TryOpenExisting("Global\GromecSyncDTW_InstanceUnique", [ref]$m)) {
            $m.Dispose()
            return $true
        }
        return $false
    } catch [System.UnauthorizedAccessException] {
        return $true
    } catch {}
    $procs = Get-WmiObject Win32_Process -Filter "Name='powershell.exe'" 2>$null
    foreach ($p in $procs) {
        if ($p.CommandLine -and $p.CommandLine -like "*SyncDTW*" -and $p.CommandLine -notlike "*MonitorSync*") {
            return $true
        }
    }
    return $false
}

function Start-Sync {
    Write-MonitorLog "RELANCE SyncDTW.ps1"
    Start-Process powershell -ArgumentList "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$syncScript`"" -WindowStyle Hidden
    $ok = $false
    for ($i = 0; $i -lt 6 -and -not $ok; $i++) {
        Start-Sleep -Seconds 5
        $ok = Is-SyncRunning
    }
    if ($ok) {
        Write-MonitorLog "OK SyncDTW demarre avec succes"
    } else {
        Write-MonitorLog "ERREUR SyncDTW n'a pas demarre"
    }
}

Write-MonitorLog "MonitorSync demarre (intervalle: ${checkInterval}s)"

if (-not (Is-SyncRunning)) {
    Write-MonitorLog "SyncDTW pas en cours - lancement initial"
    Start-Sync
}

while ($true) {
    Start-Sleep -Seconds $checkInterval
    if (-not (Is-SyncRunning)) {
        Write-MonitorLog "SyncDTW arrete detecte!"
        Start-Sync
    }
}
