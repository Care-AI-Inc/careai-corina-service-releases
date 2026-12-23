# Corina Service release scripts

This repository contains the source for the static Windows installer, updater,
scheduled-task helper and uninstaller used by Corina Service. Repository copies
are deliberately unsigned. The protected release workflow copies them to an
isolated output directory, applies channel/release constants, Authenticode-signs
the final bytes with timestamping, verifies the signatures, calculates hashes,
creates a data-only signed manifest, and publishes immutable release assets.

Do not execute scripts directly from `main`, pipe network content to `iex`, or
commit signed files back to Git. An Authenticode signature covers the exact byte
sequence; any edit, line-ending conversion or token substitution after signing
invalidates it.

## Runtime trust chain

1. The analytics-generated clinic wrapper is unique because it contains clinic
   enrolment data. Approve that wrapper by its exact SHA-256. It downloads the
   immutable `install.ps1` asset for an explicit release tag to disk.
2. The wrapper verifies the published SHA-256, a `Valid` timestamped
   Authenticode signature, and an allowed CARE AI leaf certificate thumbprint. It
   invokes the file with `&`, passing `-TrustedSignerThumbprints` and optional
   `-Instance`. It never uses `irm | iex`.
3. `install.ps1` repeats its own signature check. Its release version and manifest
   sequence are baked into the signed final file. It downloads the manifest from
   the same immutable release tag and requires the exact version and sequence.
4. The signed manifest is parsed only after Authenticode validation. The parser
   accepts one literal hashtable via `SafeGetValue`; commands, expressions,
   variables and unknown schema fields are rejected.
5. Every asset URL must exactly match the expected repository, channel tag and
   filename. Downloads are checked against manifest size and SHA-256. Each script
   and the extracted service executable must also have a valid CARE AI
   Authenticode signature from a currently trusted thumbprint.
6. The service package is inspected before extraction: rooted/traversal/ADS paths,
   duplicate case-insensitive paths, symbolic links, more than 20,000 entries and
   more than 4 GiB uncompressed data are rejected.
7. Each SYSTEM task run starts a fresh Windows PowerShell process with
   `-ExecutionPolicy Bypass`. Its inline command checks the installed updater's
   Authenticode signature, pinned thumbprint, code-signing EKU and CARE AI
   publisher identity before invoking `daily-updater.ps1` in that process.
8. The updater uses the signed `releases/latest/download/corina-<channel>.ps1`
   pointer only for discovery. Registry state enforces a monotonic sequence and
   release version. It verifies all assets before stopping the service, mirrors
   the complete staged tree so stale DLLs cannot survive, health-checks the new
   service, and restores the previous mirrored backup on failure.

TLS protects transport. The signed manifest, hashes, signatures and pinned
publisher/thumbprints provide the artifact trust boundary; a GitHub release or
account change without a trusted signing key cannot introduce executable bytes.

## PowerShell execution policy

The override expires when PowerShell exits. No script writes `CurrentUser`
or `LocalMachine` policy. Group Policy still applies. For a manual launch on a
restricted machine, verify the approved clinic wrapper's hash first, then run
it from an elevated shell with the override before `-File`.

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\Path\To\Approved-Corina-Install.ps1"
```

Existing tasks pick up the new action when a signed install or upgrade refreshes
the task. If local policy blocks the old task, run the verified installer manually.

## Checking scheduled updates

Install and upgrade verify the saved task after writing it. An already-current
updater checks the signed scripts, SYSTEM account, exact PowerShell command,
100-minute limit, catch-up and single-instance settings, and seven active daily
triggers with no expiry, delay, repetition or time limit of their own. It leaves
a healthy task alone and reports an administrator pause on a routine check.

Before repairing a stale task or creating a missing one, the helper checks
the caller's Windows identity, elevated administrator or SYSTEM role and the
task or parent folder's write permissions. Task Scheduler enforces the final
decision. Only a missing task result permits creation. A denied lookup never
causes a replacement.

If a scheduler operation fails after a service upgrade passes its health
checks, the helper warns and keeps the new service running. It skips legacy
cleanup if the replacement task is unverified. This also applies when the
v1.5.6 or v1.5.7 updater calls the new signed helper. Older versions may log
a warning at INFO level followed by an update success line. Check for
`Automatic updates are unverified` before assuming the task is working.
A fresh install treats access denial as a warning and other task failures
as installation errors. Signature, file integrity and service health checks
remain required.

On an already-current release, failure to verify or repair the task records
a FAIL entry in `update.log` and returns a failure after the midnight restart
if one is due. Unreadable task history alone only produces a warning.
Check the account and operation in the log and review Task Scheduler and
security events. A task that no longer starts cannot repair itself. After IT
resolves the issue, run the verified installer or updater manually.

Once running, the updater restores a missing or changed `ensure-updater-task.ps1`
from the signed release without stopping the service. It can also replace a
`daily-updater.ps1` that is still validly signed but differs from the release. It
cannot recover a `daily-updater.ps1` that is missing or fails signature checks,
because the task preflight refuses to start it. Run an independently verified
updater or installer in that case.

Check `Logs\update.log` under the instance state directory for preflight failures.
A manual run also reports the last task result when available. If Task Scheduler
cannot start PowerShell, check its History and Last Run Result directly.

## Manifest schema (version 1)

The final Authenticode-signed `corina-production.ps1` or
`corina-staging.ps1` contains exactly one literal hashtable:

```powershell
@{
    SchemaVersion = 1
    Channel = 'production'
    Repository = 'Care-AI-Inc/careai-corina-service-releases'
    ReleaseVersion = '1.4.0'
    Sequence = 1000004000000L
    PublishedUtc = '2026-07-22T00:00:00.000Z'
    Source = @{
        Repository = 'Care-AI-Inc/careai-corina-service'
        Commit = '<40 lowercase hex>'
        Ref = 'refs/heads/main'
        ScriptsRepository = 'Care-AI-Inc/careai-corina-service-releases'
        ScriptsCommit = '<40 lowercase hex>'
    }
    Signer = @{
        Subject = '<exact manifest certificate subject>'
        CertificateThumbprint = '<40 hex>'
        TimestampRequired = $true
    }
    NextSignerThumbprints = @('<optional next 40-hex thumbprint>')
    Assets = @{
        ServicePackage = @{ FileName = 'corina-1.4.0-win-x64.zip'; Url = '<immutable tag URL>'; Sha256 = '<64 hex>'; Size = 1L }
        InstallerScript = @{ FileName = 'install.ps1'; Url = '<immutable tag URL>'; Sha256 = '<64 hex>'; Size = 1L }
        UpdaterScript = @{ FileName = 'daily-updater.ps1'; Url = '<immutable tag URL>'; Sha256 = '<64 hex>'; Size = 1L }
        TaskHelperScript = @{ FileName = 'ensure-updater-task.ps1'; Url = '<immutable tag URL>'; Sha256 = '<64 hex>'; Size = 1L }
        UninstallerScript = @{ FileName = 'uninstall.ps1'; Url = '<immutable tag URL>'; Sha256 = '<64 hex>'; Size = 1L }
    }
}
```

Production tags are `v<version>` in
`Care-AI-Inc/careai-corina-service-releases`. Staging tags are
`staging-v<version>` in
`Care-AI-Inc/careai-corina-service-staging-releases`. The protected build uses
this production-named repository as the script source for both channels, records
that source commit in the manifest, transforms the channel constants, rejects all
unresolved placeholders/production leakage, and signs only the transformed copy.

## Installed layout and state

Production defaults:

- Service: `CorinaService` or `CorinaService-<instance>`
- Task: `CorinaProdDailyUpdater` or `CorinaProdDailyUpdater-<instance>`
- Files: `C:\Program Files\CorinaService[\<instance>]`
- Signed management files: the `Update` child directory
- Update state/log/backup: `C:\ProgramData\CareAI\CorinaService\default` or
  `C:\ProgramData\CareAI\CorinaService\<instance>`
- Registry: `HKLM\SOFTWARE\CareAI\CorinaService[\<instance>]`

Staging final assets are build-transformed to the corresponding
`CorinaService-Staging`, `CorinaStagingDailyUpdater`,
`CorinaService-Staging` filesystem/registry roots, staging backend and
`DOTNET_ENVIRONMENT=Staging`. Callers cannot select a channel or repository at
runtime.

Registry security state includes `TrustedSignerThumbprints` (REG_MULTI_SZ),
`AcceptedManifestSequence` (REG_QWORD), `InstalledReleaseVersion`, channel,
repository and accepted manifest hash. The uninstaller retains clinic enrolment
registry data deliberately but removes the service, task, installed files and
update/rollback state.

## Certificate rotation

Rotation is bounded and requires overlap:

1. Publish a fully verified release signed by the currently trusted certificate
   with the new certificate in `NextSignerThumbprints`. All executable assets in
   this release remain signed by the current certificate.
2. After the whole release verifies and passes its service health check, clients
   store only the actual manifest signer plus the announced successor(s).
3. Publish the next release signed by the new certificate. Once it verifies,
   clients store the new signer plus any newly announced successor; the old
   certificate drops out automatically.

Do not switch signing certificates without the overlap release. Do not use an
environment-variable trust override. Emergency revocation of a compromised
certificate requires a separately hash-pinned migration package/policy change;
a manifest signed only by an untrusted replacement is correctly rejected.

## Release invariants

- Build once, transform once, sign final bytes, then hash those signed bytes.
- Timestamp every Authenticode signature and fail if the timestamp is missing.
- Publish script, package and manifest assets under one immutable tag.
- Never replace/clobber an existing published asset or move a published tag.
- `latest` is only the updater discovery pointer; bootstrap installers use their
  immutable same-tag manifest.
- Keep release sequence numbers strictly increasing across a channel.
- Preserve the assurance pack described in [THREATLOCKER.md](THREATLOCKER.md).

## Tests

`tests/Security.Tests.ps1` parses every runtime script, rejects dangerous legacy
patterns, checks scheduled-task preflight controls, consumes the build-compatible
manifest fixture through the real installer parser, and tests mutable URL and
sequence rejection. On a Windows host with Pester:

```powershell
Invoke-Pester -Script .\tests\Security.Tests.ps1
```

The local shell must permit the test file under the organisation's normal policy;
do not use `ExecutionPolicy Bypass` as a test workaround.
