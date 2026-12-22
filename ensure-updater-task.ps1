# Shared scheduled-task helper for Corina Service.
#
# This is a byte-stable, Authenticode-signed release asset. Callers must verify
# its manifest hash and signature before dot-sourcing it. It never downloads or
# generates PowerShell code. The task performs an independent Authenticode,
# thumbprint and CARE AI publisher preflight before invoking the installed updater.

Set-StrictMode -Version Latest

function Test-CorinaUpdaterTask {
    param($Task, [string]$Executable, [string]$Arguments, [string[]]$DailyTimes)

    if (-not $Task -or $Task.State -eq 'Disabled' -or -not $Task.Settings.Enabled) { return $false }
    if ($Task.Principal.UserId -notin @('SYSTEM','NT AUTHORITY\SYSTEM','S-1-5-18') -or
        $Task.Principal.RunLevel -ne 'Highest') { return $false }
    # Task Scheduler stores the 100-minute limit as an ISO 8601 duration.
    if ($Task.Settings.ExecutionTimeLimit -notin @('PT1H40M','PT100M') -or
        -not $Task.Settings.StartWhenAvailable -or $Task.Settings.MultipleInstances -ne 'IgnoreNew') { return $false }

    $actions = @($Task.Actions)
    if ($actions.Count -ne 1 -or -not $actions[0] -or -not $actions[0].PSObject.Properties['Execute'] -or
        $actions[0].Execute -ne $Executable -or $actions[0].Arguments -cne $Arguments) { return $false }

    # Require local wall time. A UTC or offset boundary shifts when daylight saving changes.
    $today = [datetime]::Today.ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
    $times = @(foreach ($trigger in $Task.Triggers) {
        if (-not $trigger.Enabled -or -not $trigger.PSObject.Properties['DaysInterval'] -or $trigger.DaysInterval -ne 1) { return $false }
        if ([string]$trigger.StartBoundary -notmatch '^(\d{4}-\d{2}-\d{2})T(\d{2}:\d{2}):00$') { return $false }
        # The schedule must already be active and must never expire.
        if ($Matches[1] -gt $today -or $trigger.EndBoundary) { return $false }
        # Reject per-trigger overrides. A saved trigger has an empty Repetition object, so check its interval.
        if ($trigger.ExecutionTimeLimit -or $trigger.RandomDelay -or
            ($trigger.Repetition -and $trigger.Repetition.Interval)) { return $false }
        $Matches[2]
    })
    return (($times | Sort-Object) -join ',') -eq ($DailyTimes -join ',')
}

function Ensure-CorinaUpdaterTask {
    [CmdletBinding()]
    param(
        [string]$Instance,
        [Parameter(Mandatory)][string]$TaskName,
        [Parameter(Mandatory)][string]$UpdateRoot,
        [Parameter(Mandatory)][string]$RegistryPath,
        [string[]]$LegacyTaskNames = @(),
        [string[]]$LegacyShimPaths = @(),
        [switch]$ForceRecreate,
        [switch]$PreserveDisabled,
        [string]$StateRoot,
        [scriptblock]$Log = { param($Message) Write-Host "    -> $Message" }
    )

    if ($Instance -and $Instance -notmatch '^[A-Za-z0-9](?:[A-Za-z0-9_-]*[A-Za-z0-9])?$') {
        throw "Invalid Corina registry instance '$Instance'."
    }
    if ($TaskName -notmatch '^[A-Za-z][A-Za-z0-9_-]{2,127}$') {
        throw "Unsafe updater task name '$TaskName'."
    }

    $updaterPath = Join-Path $UpdateRoot 'daily-updater.ps1'
    if (-not (Test-Path -LiteralPath $updaterPath -PathType Leaf)) {
        throw "Verified updater script is missing: $updaterPath"
    }
    if (-not (Test-Path -LiteralPath $RegistryPath)) {
        throw "Corina registry path is missing: $RegistryPath"
    }

    # The preflight is intentionally part of the task action. It executes before
    # daily-updater.ps1 is loaded, preventing a modified on-disk updater from
    # gaining SYSTEM execution even when the machine execution policy is permissive.
    $quotedUpdater = $updaterPath.Replace("'", "''")
    $quotedRegistry = $RegistryPath.Replace("'", "''")
    $quotedInstance = if ($Instance) { $Instance.Replace("'", "''") } else { $null }
    $instanceInvocation = if ($quotedInstance) { "& `$scriptPath -Instance '$quotedInstance'" } else { '& $scriptPath' }

    # The previous signed updater loads the new helper before it can pass this parameter.
    if (-not $PSBoundParameters.ContainsKey('StateRoot')) {
        $StateRoot = Get-Variable -Name stateRoot -Scope 1 -ValueOnly -ErrorAction SilentlyContinue
    }
    $quotedLog = ''
    if ($StateRoot) {
        $logDir = Join-Path $StateRoot 'Logs'
        if (-not (Test-Path -LiteralPath $logDir -PathType Container)) {
            New-Item -ItemType Directory -Path $logDir -Force | Out-Null
        }
        $quotedLog = (Join-Path $logDir 'update.log').Replace("'", "''")
    }

    $preflight = @"
`$ErrorActionPreference='Stop';
`$stage='checking execution policy';
try {
  `$scriptPath='$quotedUpdater';
  `$registryPath='$quotedRegistry';
  if ((Get-ExecutionPolicy) -eq 'Restricted') { `$stage='checking execution policy (Restricted by Group Policy)'; throw 'Group Policy blocks PowerShell scripts for the Corina updater task. Contact your administrator.' };
  `$stage='reading trusted signer state';
  `$stored=@((Get-ItemProperty -LiteralPath `$registryPath -Name TrustedSignerThumbprints -ErrorAction Stop).TrustedSignerThumbprints);
  `$allowed=@(`$stored | ForEach-Object { ([string]`$_).Replace(' ','').ToUpperInvariant() } | Where-Object { `$_ -match '^[0-9A-F]{40}$' } | Select-Object -Unique);
  if (`$allowed.Count -eq 0 -or `$allowed.Count -ne `$stored.Count) { throw 'Trusted signer registry state is empty or invalid.' };
  `$stage='verifying the installed updater';
  if (-not (Test-Path -LiteralPath `$scriptPath -PathType Leaf)) { throw 'Installed updater is missing.' };
  `$signature=Get-AuthenticodeSignature -FilePath `$scriptPath;
  if (`$signature.Status -ne 'Valid' -or -not `$signature.SignerCertificate) { throw ('Updater signature is not valid: '+`$signature.Status) };
  `$certificate=`$signature.SignerCertificate;
  `$thumbprint=`$certificate.Thumbprint.Replace(' ','').ToUpperInvariant();
  if (`$thumbprint -notin `$allowed) { throw 'Updater signer thumbprint is not trusted.' };
  `$simple=(`$certificate.GetNameInfo([Security.Cryptography.X509Certificates.X509NameType]::SimpleName,`$false) -replace '[^A-Za-z0-9]','').ToUpperInvariant();
  if (`$simple -cne 'CAREAIPTYLTD') { throw 'Updater publisher common name mismatch.' };
  `$subject=(([string]`$certificate.Subject) -replace '[^A-Za-z0-9=,.]','').ToUpperInvariant();
  if (`$subject -notmatch '(?:^|,)O=CAREAIPTYLTD(?:,|$)' -or `$subject -notmatch '(?:^|,)C=AU(?:,|$)' -or `$subject -notmatch '(?:^|,)(?:SERIALNUMBER|OID.2.5.4.5)=38681904512(?:,|$)') { throw 'Updater publisher identity mismatch.' };
  `$codeSigning=`$false; foreach (`$extension in `$certificate.Extensions) { if (`$extension.Oid.Value -eq '2.5.29.37') { `$eku=[Security.Cryptography.X509Certificates.X509EnhancedKeyUsageExtension]`$extension; if (`$eku.EnhancedKeyUsages | Where-Object { `$_.Value -eq '1.3.6.1.5.5.7.3.3' }) { `$codeSigning=`$true } } }; if (-not `$codeSigning) { throw 'Updater certificate lacks the code-signing EKU.' };
  `$stage='running the signed updater';
  $instanceInvocation;
  if (-not `$?) { throw 'Updater invocation failed.' };
  exit 0;
} catch {
  `$failure=`$_;
  [Console]::Error.WriteLine('Corina updater failed while '+`$stage+': '+`$failure);
  if ('$quotedLog') {
    try {
      `$line='['+[DateTimeOffset]::Now.ToString('o')+'] [FAIL] Scheduled task failed while '+`$stage+' ('+`$failure.Exception.GetType().Name+').';
      `$line | Out-File -LiteralPath '$quotedLog' -Append -Encoding utf8;
    } catch {};
  };
  exit 1
}
"@ -replace "[\r\n]+", ' '

    $powershellExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    # The override expires with this task process. Group Policy still takes precedence.
    $taskArgument = "-NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -Command `"$preflight`""
    $taskAction = New-ScheduledTaskAction -Execute $powershellExe -Argument $taskArgument
    $principal = New-ScheduledTaskPrincipal -UserId SYSTEM -LogonType ServiceAccount -RunLevel Highest
    $settings = New-ScheduledTaskSettingsSet -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Minutes 100) -StartWhenAvailable
    $desiredTimes = @('00:00', '07:00', '09:00', '11:00', '13:00', '15:00', '17:00')
    $triggers = @($desiredTimes | ForEach-Object {
        $at = [datetime]::ParseExact($_, 'HH:mm', [Globalization.CultureInfo]::InvariantCulture)
        $trigger = New-ScheduledTaskTrigger -Daily -At $at
        # The cmdlet stores UTC, which pins runs to a fixed UTC time across daylight saving.
        $trigger.StartBoundary = $at.ToString("yyyy-MM-dd'T'HH:mm:ss", [Globalization.CultureInfo]::InvariantCulture)
        $trigger
    })

    $lookup = @{ TaskName = $TaskName; TaskPath = '\' }
    $expected = @{ Executable = $powershellExe; Arguments = $taskArgument; DailyTimes = $desiredTimes }
    $existing = Get-ScheduledTask @lookup -ErrorAction SilentlyContinue
    # A prior exit code can help diagnose manual repairs. It is not proof of bad configuration.
    if ($existing -and $existing.State -ne 'Running') {
        try {
            $info = Get-ScheduledTaskInfo @lookup -ErrorAction Stop
            if ($info.LastTaskResult -notin @(0, 0x41301, 0x41303)) {
                & $Log ("Scheduled task '$TaskName' last ran at {0} with result 0x{1:X8}. Check Task Scheduler history and update.log." -f $info.LastRunTime, $info.LastTaskResult) WARN
            }
        } catch {
            & $Log "Could not read the last result for scheduled task '$TaskName': $_" WARN
        }
    }
    if ($existing -and $PreserveDisabled -and ($existing.State -eq 'Disabled' -or -not $existing.Settings.Enabled)) {
        & $Log "Scheduled task '$TaskName' is disabled. Confirm with the administrator before enabling it." WARN
        return
    }
    if ($existing -and $ForceRecreate) {
        & $Log "Replacing existing scheduled task: $TaskName"
        Unregister-ScheduledTask @lookup -Confirm:$false -ErrorAction Stop
        $existing = $null
    }

    if (-not (Test-CorinaUpdaterTask -Task $existing @expected)) {
        $definition = @{ Action = $taskAction; Trigger = $triggers; Principal = $principal; Settings = $settings }
        if ($existing) {
            & $Log "Refreshing scheduled task '$TaskName' because its configuration has changed."
            Set-ScheduledTask @lookup @definition -ErrorAction Stop | Out-Null
        } else {
            & $Log "Creating missing scheduled task '$TaskName'."
            Register-ScheduledTask @lookup @definition -ErrorAction Stop | Out-Null
        }

        $registered = Get-ScheduledTask @lookup -ErrorAction Stop
        if (-not (Test-CorinaUpdaterTask -Task $registered @expected)) {
            throw "Scheduled task '$TaskName' failed verification. Check its enabled state, SYSTEM principal, PowerShell action, settings and daily triggers."
        }
    }
    & $Log "Verified scheduled task '$TaskName' with its signed updater preflight and seven daily triggers."

    foreach ($legacyTaskName in @($LegacyTaskNames | Select-Object -Unique)) {
        if ($legacyTaskName -and $legacyTaskName -ne $TaskName -and (Get-ScheduledTask -TaskPath '\' -TaskName $legacyTaskName -ErrorAction SilentlyContinue)) {
            & $Log "Removing legacy scheduled task: $legacyTaskName"
            Unregister-ScheduledTask -TaskPath '\' -TaskName $legacyTaskName -Confirm:$false
        }
    }

    foreach ($legacyShimPath in @($LegacyShimPaths | Select-Object -Unique)) {
        if ($legacyShimPath -and (Test-Path -LiteralPath $legacyShimPath -PathType Leaf)) {
            & $Log "Removing obsolete downloader shim: $legacyShimPath"
            Remove-Item -LiteralPath $legacyShimPath -Force -ErrorAction SilentlyContinue
        }
    }
}
