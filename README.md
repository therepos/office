## Usage

Add-ins for Excel, Word and PowerPoint on Windows, installed and updated by one installer, plus two add-ins for Office on the web.

## Structure

```
office
├── .github
│   └── workflows
├── excelUI
│   └── packs
│       └── <pack>
├── wordUI
├── deckUI
├── outlookJS
├── excelJS
└── scripts
    ├── build.sh
    ├── vbabuild.py
    ├── vbaseal.py
    ├── setup.ps1
    ├── setup.cmd
    ├── mksetup.ps1
    └── compile-check.ps1
```

- **workflows** - every change to `main` builds the add-ins and publishes them as one release. Only the newest 2 releases stay.
- **excelUI** - the Excel add-in: its code, its ribbon (`excelUI.xml`) and the shell the build starts from.
  - **packs** - optional features of excelUI for one entity or project, switched on or off in the installer.
- **wordUI** - the same for Word.
- **deckUI** - the same for PowerPoint.
- **outlookJS** - the add-in for Outlook on the web. It runs from a web page, so it is installed on its own and is not in the releases.
- **excelJS** - the same for Excel on the web.
- **build.sh** - builds and seals every add-in and pack. No Office needed.
- **vbabuild.py** - builds an add-in from its code, ribbon and shell.
- **vbaseal.py** - seals a built add-in so the VBA editor cannot open its code.
- **setup.ps1** - the installer.
- **setup.cmd** - the wrapper that `mksetup.ps1` joins with the installer to make `officeUIsetup.cmd`.
- **compile-check.ps1** - compiles every module in the real Office apps, which the build does not do.

## Installer

```
officeUIsetup.cmd
├── excelUI, wordUI, deckUI
│   ├── Install
│   ├── Update
│   └── Packs
├── Install all
└── Remove
```

- **Run** - download `officeUIsetup.zip`, unzip it and double-click `officeUIsetup.cmd`. No admin needed. Close the Office app first.
- **Update** - also updates the packs that are on, and replaces the old `excelEY` with the EY pack.
- **Packs** - excelUI only. A pack that is on adds its own group at the right end of the ExcelUI tab.
- **Install all** - all three at once; it reads `Update all` once they are installed.
- **Remove** - lists every add-in found for Excel, Word and PowerPoint, also ones from elsewhere, and asks before removing.

## Check

- **Run** - on a Windows PC with Office, paste into PowerShell: `irm https://raw.githubusercontent.com/therepos/office/main/scripts/compile-check.ps1 | iex`
- **Result** - prints `PASS` per add-in, or the file and line of the error. Nothing is saved or installed.
- **Trust** - each Office app needs "Trust access to the VBA project object model" on once, under Trust Center > Macro Settings.

## References

- [Download officeUIsetup.zip](https://github.com/therepos/office/releases/latest/download/officeUIsetup.zip)
- [outlookJS](outlookJS/README.md)
- [excelJS](excelJS/README.md)
- [Office RibbonX Editor](https://github.com/fernandreu/office-ribbonx-editor)
