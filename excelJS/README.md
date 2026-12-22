## Usage

1. Download [manifest.xml](manifest.xml).
2. In Excel on the web: **Home > Add-ins > More Add-ins > Upload My Add-in**, pick `manifest.xml`.
3. The **Excel Tools** tab is on the ribbon.

## Structure

```
excelJS
├── manifest.xml
├── commands.html
├── taskpane.html
├── taskpane.css
├── features.js
└── icons
```

- **manifest.xml** - what Excel installs. Its addresses point to `https://therepos.github.io/office/excelJS/`.
- **commands.html** - connects the ribbon buttons to `features.js`.
- **taskpane.html**, **taskpane.css** - the pane and its look.
- **features.js** - what each button does.

## References

- [Office Add-ins with the add-in only manifest](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/xml-manifest-overview?tabs=tabid-1)
