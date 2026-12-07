# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

NearLock is a Windows-only tray app that locks the PC (`LockWorkStation()`) when a paired Bluetooth device (usually a phone connected through Phone Link) goes out of range. Almost all of the code lives in **one file, `NearLock-Single.ps1`** (Windows PowerShell 5.1, WinForms, WinRT, inline C# via `Add-Type`). There is no test suite, no linter, and no build system apart from ps2exe.

## Commands

```powershell
# Run from source (shows errors in the console; good for debugging)
powershell -ExecutionPolicy Bypass -File NearLock-Single.ps1

# Run hidden, the way users and the watchdog launch it
wscript.exe NearLock.vbs          # preferred: no conhost flash on Win11
NearLock.bat                      # older launcher, flashes a console

# Run only the watchdog check (restarts NearLock if the mutex is free and .stopped is absent)
powershell -ExecutionPolicy Bypass -File NearLock-Single.ps1 --watchdog

# Build the EXE (needs: Install-Module ps2exe -Scope CurrentUser)
Invoke-ps2exe -inputFile "NearLock-Single.ps1" -outputFile "NearLock.exe" -noConsole -title "NearLock" -version "<x.y.z.0>"

# Syntax check without running
powershell -NoProfile -Command '$t=$null; $e=$null; $null = [System.Management.Automation.Language.Parser]::ParseFile((Resolve-Path NearLock-Single.ps1).Path, [ref]$t, [ref]$e); $e'
```

Only one instance can run (`Global\NearLock-mutex`). Before testing a change, exit the running instance from its tray menu. Killing the process leaves no `.stopped` flag, so the watchdog task relaunches the old copy within 2 minutes.

Runtime state lives in `%LOCALAPPDATA%\NearLock\`: `config.json` (`deviceMAC`, `deviceBLEMAC`, `deviceName`, `startOnBoot`), `logs\NearLock_yyyy-MM-dd.log`, the `.stopped` flag, and the generated `NearLock-Watchdog.vbs`.

## Architecture

### Two threads that talk only through files
- **UI thread (main script):** WinForms `NotifyIcon` tray, settings and device-picker dialogs, first-run wizard, live log window, then `[Application]::Run()`.
- **Monitor runspace (`$script:monitorScript`, started by `Start-Monitor`):** a separate STA runspace that runs the detection state machine in a `while ($true)` loop. It gets only `$configPath` and `$logDir` as arguments. It has to re-import WinRT types and define its own `Await-WinRT`/`Write-Log`, because functions from the main scope are not visible there. The C# `[BT]` class is visible, because `Add-Type` loads it AppDomain-wide.
- **The tray icon is driven by parsing the log file.** A 4 s `Timer` reads the last lines of today's log and matches strings such as `CONNECTE (`, `RECONNECTE (`, `DECONNECTE`, `Away N`, `Confirm`, `Threshold`, `LOCKING`, `searching`, `No device`, `false alarm`. **If you change a `Write-Log` message in the monitor, update the regexes in the status timer too** (and the reverse). Note that `CONNECTE` is also a substring of `DECONNECTE`, so the order of the checks matters.
- Changing the device in Settings saves `config.json` and restarts the runspace (`Stop-Monitor`/`Start-Monitor`).

### Detection state machine (inside the monitor)
`SEARCHING → CONNECTED → FADING → CONFIRMING → lock`, and any state can drop to a grace period. Tuning constants sit at the top of the monitor script (`$pollInterval`, `$missesForFading`, `$lockCountdown`, `$graceAfterWake`, …). The README's timing table is out of date; the code is the source of truth.
- `Test-Fast` = Classic BT connection status (`[BT]` P/Invoke into `bthprops.cpl`) + BLE GATT in uncached mode (WinRT `BluetoothLEDevice`). `Test-Deep` adds an active radio inquiry (`Test-ClassicScan`).
- Every detection result is a structured object with `Ok` (the API worked) and `Present`. API failures (`Ok = $false`) count toward `$btErrorMax`, which triggers a grace period instead of a lock. This keeps a broken BT stack from locking the PC.
- If the gap between two polls is over 45 s, the monitor treats it as a wake/resume, resets to SEARCHING, and waits `$graceAfterWake`.
- Before locking, it runs two confirmation passes (a deep scan, then a recheck). Finding the device in either pass logs a "false alarm".

### Startup and watchdog
- Start-on-boot is a **Scheduled Task `NearLock-Watchdog`**: an at-logon trigger repeated every 2 min, which runs the script with `--watchdog`. The older `HKCU\...\Run` key is only read for migration and is deleted whenever the setting is saved.
- `Resolve-NearLockLaunch` picks how to relaunch. When running as the ps2exe build `NearLock.exe`, it relaunches itself. When running as the `.ps1`, it goes through `powershell.exe -ExecutionPolicy Bypass` (the unsigned EXE can be blocked by Smart App Control), and the task calls `wscript.exe` on a generated `.vbs` so no console window flashes.
- At every normal startup the script checks that the task's action matches the current launch mode and recreates the task if not.
- **Exit** from the tray writes `.stopped` so the watchdog does not restart NearLock. Every normal launch deletes that flag.
- At boot, WinRT types may not be ready yet, so they are loaded in a retry loop at the top of the script.

### Gotchas
- **Every uncached GATT discovery (`Test-BLEGatt`) permanently leaks ~1 handle inside the `bthserv` service.** This was measured, and it happens even when every object is disposed. Over 19 days of polling every 4 s it reached ~92k handles (~1 GB). Killing NearLock does not free them; only restarting bthserv or rebooting does. Keep BLE GATT probes throttled (`$bleSearch*` in SEARCHING) and never call it on a fast loop. WinRT objects are freed with `.Dispose()`, because `.Close()` does not exist in PS 5.1.
- Target Windows PowerShell 5.1 syntax, not PowerShell 7. ps2exe compiles against 5.1.
- `Resolve-NearLockLaunch` and `Ensure-WatchdogVbs` contain a hard-coded fallback path (`C:\Users\bd200\Scripts\NearLock-GitHub\...`) that is used only when `$PSCommandPath` and `$PSScriptRoot` are both empty.
- Comments and user-facing log strings mix French and English (`CONNECTE`, `Raccourci cree…`). Keep the existing log tokens exactly as they are, since the tray parser depends on them.
- `*.exe` is gitignored. `NearLock.exe` in the working tree is a local build and is published through GitHub Releases.
