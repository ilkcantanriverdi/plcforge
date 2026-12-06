# PLCForge — DB tools for TIA Portal (WinCC 8.1 / Siemens HMI / Weintek)
Version 1.9.0 · Developed by I.T

Reads the DBs of a TIA Portal project through TIA Openness and generates:
- **WinCC 8.1** tag Excel (Configuration Studio import)
- **Siemens HMI** discrete alarms Excel (TIA import)
- **Weintek EasyBuilder Pro** Event (Alarm) Log `.xls`

Nothing is downloaded to the PLC and the TIA project is never saved.

## Installation
1. TIA Portal V21 with the "TIA Openness" component.
2. Your Windows user must be in the **Siemens TIA Openness** group (Computer Management > Local Users and Groups). Sign out and in again after adding it.
3. Extract the folder and run `PLCForge.exe`.
4. To stop the TIA access prompt, run `ALLOW_TIA_ACCESS.ps1` once as administrator (right-click > Run with PowerShell). Run it again if you move the exe. Otherwise answer "Yes to all" on the first prompt.

## Use
1. **Open project…** and pick a `.ap14` … `.ap21` file. The project is scanned automatically.
   - If it is already open in TIA, the tool attaches to that instance.
   - Older versions are upgraded in a temporary copy; the original is untouched.
2. Choose the PLC, tick DB types, then tick DBs in the table (Select all / none toggles).
3. Pick a tab and generate. Hover over fields for details.

### WinCC 8.1
Needs a tag export from WinCC Configuration Studio as template (connections and structure types are read from it). DBs already present at the same connection + DB address are skipped. "Save as new Excel" keeps the template unchanged; otherwise it is updated in place with a `.bak` copy.

### Siemens HMI
Existing alarm export is optional; without it a new file is created (IDs from 1). Rules:
- Analog: alarm bit 0 SensFault, 1 HH, 2 H (Warning), 3 L (Warning), 4 LL, 9 Constant Value Fault
- ControlFlex / ControlFlexVfd: alarm bit 0 Trip, 1 Feedback
- DigitalStatus: status bit 0
- Maintanence: alarm bit 0

Trigger tag is `<DB>_alarm` / `<DB>_status`; it must exist in the HMI. Import in TIA: HMI alarms > Discrete alarms > Import.

### Weintek EasyBuilder Pro
Members: `atRed`; `fault.trip` (MP-CB Trip), `fault.feedBack` (Not Running); `fault.sensorFault/HH/H/L/LL/constantValue`. H and L are Category 1, the rest Category 0.
- Tag path `<PLC>.Blocks.<folders>.<DB>.<member>`; TIA tags must be imported into EBPro first.
- Address `DBnBit-<DB><4-digit byte><bit>` — requires a Standard (non-optimized) DB.
- Import in EBPro: Event (Alarm) Log > Import. Try on a project copy first.

## Self-test
```
PLCForge.exe --self-test-hmi HMIAlarms.xlsx
```
