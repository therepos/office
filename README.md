## Usage

Download [officeUIsetup.zip](https://github.com/therepos/office/releases/latest/download/officeUIsetup.zip),
unzip it and double-click `officeUIsetup.cmd`. Pick an add-in, or all of them.

- **excelUI** - Excel.
- **wordUI** - Word.
- **deckUI** - PowerPoint.
- [outlookJS](outlookJS/README.md) - Outlook on the web, installed on its own.
- [excelJS](excelJS/README.md) - Excel on the web, installed on its own.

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

- **workflows** - on every change to `main`, GitHub builds the add-ins, publishes them as one release and
   deletes merged branches. The newest 2 releases stay. Other branches get a build check only.
- **excelUI**, **wordUI**, **deckUI** - one add-in each: its modules (`.bas`, `.cls`, `.frm`), its ribbon
   (`<name>.xml`) and its shell.
- **packs** - optional features of excelUI for one entity or project, such as `EY`.
- **outlookJS**, **excelJS** - the web add-ins. They run from a web page, so they are not in the releases.
- **build.sh** - builds and seals every add-in and pack, with the two scripts below.
- **vbabuild.py** - builds the add-in from the modules, the ribbon and the shell. No Office needed.
- **vbaseal.py** - seals the built add-in so the VBA editor cannot open its code.
- **setup.ps1** - the installer.
- **setup.cmd**, **mksetup.ps1** - make the `officeUIsetup.cmd` of each release. Its zip has the add-ins too.
- **compile-check.ps1** - compiles every module in the real Office apps. See Compile check below.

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

- **`officeUIsetup.cmd`** - double-click to run. No admin needed. Close the Office app first.
- **Install** - downloads the latest release and sets it to load when the Office app starts.
- **Update** - the same, over the installed one. Also updates the packs that are on, and
   replaces the old `excelEY` with the EY pack.
- **Packs** - excelUI only. A key switches a pack on or off. A pack that is on adds its own group at
   the right end of the ExcelUI tab.
- **Install all** - all three at once. `Update all` once they are installed.
- **Remove** - lists every add-in found for Excel, Word and PowerPoint, also ones from elsewhere. A key
   marks one or more, Enter removes the marked ones, after asking.
- The keys are the same on every screen: `<` back. `>` more. `Esc` main menu. `0` exits.

## Changes

```
<add-in>
├── *.bas, *.cls, *.frm
├── <add-in>.xml
└── <add-in>.xlam, .dotm, .ppam
```

- **`*.bas`, `*.cls`, `*.frm`** - the code. A form (`.frm`) adds its controls in code. Edit and merge to `main`. Nothing is built by hand.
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

- [outlookJS](outlookJS/README.md)
- [excelJS](excelJS/README.md)
- [Office RibbonX Editor](https://github.com/fernandreu/office-ribbonx-editor)
