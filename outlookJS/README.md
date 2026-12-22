## Usage

1. Download [manifest.xml](manifest.xml).
2. In Outlook on the web: **Add-ins > Get Add-ins > My add-ins > Custom add-ins > Upload**, pick `manifest.xml`.
3. Compose a message: **Add-ins > OfficeJS Tools** on the ribbon.

## Structure

```
outlookJS
├── manifest.xml
├── taskpane.html
├── taskpane.css
├── features.js
├── blank.html
├── icons
└── backup
```

- **manifest.xml** - what Outlook installs. Its addresses point to `https://therepos.github.io/office/outlookJS/`.
- **taskpane.html**, **taskpane.css** - the pane and its look.
- **features.js** - what each button does. A new button goes in `taskpane.html` and here.
- **blank.html** - the page Outlook shows when reading a message.
- **backup** - an earlier version of the features.

## References

- [Office Add-ins with the add-in only manifest](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/xml-manifest-overview?tabs=tabid-1)
