## Office add-ins

| Add-in | For | Install |
| --- | --- | --- |
| excelUI | Excel | [excelUI.zip](https://github.com/therepos/office/releases?q=excelUI-v&expanded=true) |
| wordUI | Word | [wordUI.zip](https://github.com/therepos/office/releases?q=wordUI-v&expanded=true) |
| deckUI | PowerPoint | [deckUI.zip](https://github.com/therepos/office/releases?q=deckUI-v&expanded=true) |
| officejs | Outlook and Excel on the web | see [officejs](officejs/README.md) |

## Usage

1. Download the add-in's zip from its latest release (table above).
2. Unzip it and double-click `<name>setup.cmd`. Press `1` to install or update, `3` (excelUI) or `2` to remove. No admin needed; close the Office app first.
3. Open the Office app: the add-in's tab is on the ribbon.

### Packs (excelUI)

A pack is an optional set of features for one entity or project, such as `EY`. In `excelUIsetup.cmd` choose `2 Packs` and press a pack's key to switch it on or off. A pack that is on adds its own group to the ExcelUI tab; switching it off removes it again and leaves excelUI as it was.

## Changing an add-in

Edit the sources and merge to `main`. The release workflow builds the add-in from source (no Office involved), seals its VBA project and publishes a release; nothing is built by hand.

| What | Where |
| --- | --- |
| VBA modules | `<add-in>/*.bas`, `*.cls` |
| Ribbon | `<add-in>/<add-in>.xml`. A button runs the macro named in its `tag` (`onAction="RunByName"`) |
| A new excelUI pack | a folder `excelUI/packs/<pack>` (copy `EY`), and one row in `$Addins` in `scripts/setup.ps1` |
| Installer | `scripts/setup.ps1`, the one installer of every add-in; each release packs it into `<name>setup.cmd` |

The add-in file in each folder (`excelUI.xlam`, `wordUI.dotm`, `deckUI.ppam`, `deckUI.pptm`) is only the shell the build starts from (sheets, styles, references). Its own code is ignored, so it does not need updating when the sources change.

Every branch push and pull request runs a build check: a ribbon button without its macro stops it. The released file is sealed: the VBA editor cannot open its project.

## Compile check

The build does not compile the VBA, so a typing mistake in a module would only show up in the Office app. To compile every module of `main` in the real apps, paste this into PowerShell on a Windows PC with Office:

```powershell
irm https://raw.githubusercontent.com/therepos/office/main/scripts/compile-check.ps1 | iex
```

It prints `PASS` per add-in, or the file and line of the compile error. To check a branch before merging it, or some add-ins only: `& ([scriptblock]::Create((irm <same address>))) -Branch my-branch -Product excelUI, excelUI-EY`. Nothing is saved or installed. Each Office app needs "Trust access to the VBA project object model" turned on once (File > Options > Trust Center > Trust Center Settings > Macro Settings).

## Structure

```
office
├── excelUI                 # Excel add-in: modules, excelUI.xml (ribbon), excelUI.xlam (shell)
│   └── packs
│       └── EY              # pack: modules, EY.xml (its ribbon group), excelUI-EY.xlam (shell)
├── wordUI                  # Word add-in: modules, wordUI.xml, wordUI.dotm
├── deckUI                  # PowerPoint add-in: modules, deckUI.xml, deckUI.ppam (shell), deckUI.pptm (compile check)
├── officejs                # web add-ins (Office.js), served by GitHub Pages
├── scripts
│   ├── vbabuild.py         # sources + shell -> add-in, no Office
│   ├── vbaseal.py          # seal the VBA project of a built add-in
│   ├── setup.ps1           # the installer (menus, install, update, remove, packs)
│   ├── setup.cmd           # launcher that setup.ps1 is appended to
│   ├── mksetup.ps1         # setup.cmd + setup.ps1 -> <name>setup.cmd
│   └── compile-check.ps1   # compile every add-in in real Office
└── .github
    └── workflows           # release.yml (shared steps), ci-<add-in>.yml, ci-excelUI-packs.yml, ci-build.yml
```

## Resources

- [Office RibbonX Editor](https://github.com/fernandreu/office-ribbonx-editor)
