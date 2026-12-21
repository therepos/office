## Usage

Download the zip from the add-in's latest release, unzip it and double-click `<name>setup.cmd`.

- [excelUI](https://github.com/therepos/office/releases?q=excelUI-v&expanded=true) - Excel.
- [wordUI](https://github.com/therepos/office/releases?q=wordUI-v&expanded=true) - Word.
- [deckUI](https://github.com/therepos/office/releases?q=deckUI-v&expanded=true) - PowerPoint.
- [officejs](officejs/README.md) - Outlook and Excel on the web.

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
├── officejs
└── scripts
    ├── vbabuild.py
    ├── vbaseal.py
    ├── setup.ps1
    ├── setup.cmd
    ├── mksetup.ps1
    ├── tidy-releases.sh
    └── compile-check.ps1
```

- **workflows** - on every change to `main`, GitHub builds the add-in, publishes a release and deletes
   merged branches. Other branches get a build check only.
- **excelUI**, **wordUI**, **deckUI** - one add-in each: its modules (`.bas`, `.cls`), its ribbon
   (`<name>.xml`) and its shell.
- **packs** - optional features of excelUI for one entity or project, such as `EY`.
- **officejs** - the web add-ins.
- **vbabuild.py** - builds the add-in from the modules, the ribbon and the shell. No Office needed.
- **vbaseal.py** - seals the built add-in so the VBA editor cannot open its code.
- **setup.ps1** - the one installer of every add-in.
- **setup.cmd**, **mksetup.ps1** - pack the installer into the `<name>setup.cmd` of each release.
- **tidy-releases.sh** - keeps the newest 2 releases of each add-in and marks the newest `(latest)`.
- **compile-check.ps1** - compiles every module in the real Office apps. See Compile check below.

## Installer

```
<name>setup.cmd
├── Install
├── Update
├── Packs
└── Remove
```

- **`<name>setup.cmd`** - double-click to run. No admin needed. Close the Office app first.
- **Install** - downloads the latest release and sets it to load when the Office app starts.
- **Update** - the same, over the installed one. Also replaces the old `excelEY` with the EY pack.
- **Packs** - excelUI only. A key switches a pack on or off. A pack that is on adds its own group to
   the ExcelUI tab.
- **Remove** - lists every add-in found for that Office app, also ones from elsewhere. A key removes
   that one, after asking.
- The keys are the same on every screen: `<` back. `>` more. `Esc` main menu. `0` exits.

## Changes

```
<add-in>
├── *.bas, *.cls
├── <add-in>.xml
└── <add-in>.xlam, .dotm, .ppam
```

- **`*.bas`, `*.cls`** - the code. Edit and merge to `main`. Nothing is built by hand.
- **`<add-in>.xml`** - the ribbon. A button runs the macro named in its `tag`. A button without its
   macro stops the build.
- **`.xlam`, `.dotm`, `.ppam`** - the shell the build starts from. Its own code is ignored, so it
   never needs updating.
- **New pack** - copy `excelUI/packs/EY` to `excelUI/packs/<pack>` and add one row to `$Addins` in
   `setup.ps1`.

## Compile check

The build does not compile the code. To compile every module of `main`, paste this into PowerShell
on a Windows PC with Office:

```powershell
irm https://raw.githubusercontent.com/therepos/office/main/scripts/compile-check.ps1 | iex
```

- Prints `PASS` per add-in, or the file and line of the error. Nothing is saved or installed.
- `-Branch <name>` checks a branch before it is merged. `-Product excelUI, excelUI-EY` checks some
   add-ins only. Both need `& ([scriptblock]::Create((irm <address>)))` in place of `| iex`.
- Each Office app needs "Trust access to the VBA project object model" turned on once, under
   File > Options > Trust Center > Trust Center Settings > Macro Settings.

## References

- [officejs](officejs/README.md)
- [Office RibbonX Editor](https://github.com/fernandreu/office-ribbonx-editor)
