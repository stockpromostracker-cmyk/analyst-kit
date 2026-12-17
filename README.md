# Analyst Kit (Team)

An Excel and Word add-in for equity research models: model checks, audit of a cell, number formats, house style for tables and charts, tools (share, lock estimates, archive, shorten, tidy), quick sheets, and figures linked from Excel into Word.

It is a static web add-in: these files are the whole add-in, served from GitHub Pages. Nothing runs on a server.

## Install (Windows)

1. Save [`manifests/analyst-kit.xml`](manifests/analyst-kit.xml) in a shared network folder. The one file installs both Excel and Word.
2. Excel: File, Options, Trust Center, Trust Center Settings, Trusted Add-in Catalogs. Paste the folder's network path as Catalog Url, Add catalog, tick Show in Menu, OK.
3. Restart Excel. Home, Add-ins, Advanced, Shared Folder, **Analyst Kit (Team)**. The Analyst Kit tab appears.
4. Word: the same, **Analyst Kit (Team)**. Its button, Linked figures, is on the Home tab.

No network folder: Office's developer sideload takes a local file. In PowerShell (no admin), with the path to the file:

```
New-Item -Path "HKCU:\Software\Microsoft\Office\16.0\WEF\Developer" -Force | Out-Null; New-ItemProperty -Path "HKCU:\Software\Microsoft\Office\16.0\WEF\Developer" -Name "AnalystKitTeam" -PropertyType String -Force -Value "C:\path\to\analyst-kit.xml"
```

Restart Excel and Word; the add-in loads by itself. To remove it, delete the value `AnalystKitTeam` under that registry key.

Mac and the web: see the [install page](https://stockpromostracker-cmyk.github.io/analyst-kit/).

## Data

Data functions (`AK.PRICE`, `AK.NUM`, `AK.MCAP`, …) need a source, chosen in the Excel pane under Data, Data source. Without one they show `#N/A` with the reason. FX comes free from the ECB. An MCP server can be connected now; a FactSet adapter is prepared. How a source plugs in: [PROVIDERS.md](PROVIDERS.md).

## Word links

Excel sends tables, numbers and chart pictures; Word inserts and refreshes them. They are kept in the add-in's storage on the PC, so Excel and Word must be on the same PC. Excel and Word load as one add-in so they share that storage; this has not been tried in real Office yet. If Word's list stays empty: in Excel, Word tab, **Copy for Word**; in Word, Linked figures, **Paste from Excel**, Ctrl+V, Add.
