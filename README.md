# PS Batch Printing

Windows batch printing tool for PDFs and Office documents.

## Quick start

Double-click `ps-batchprinting.cmd`.

## CLI usage

```powershell
.\ps-batchprinting.ps1 -Files "a.pdf", "b.docx" -PrinterName "HP LaserJet" -DelaySeconds 4
```

| Parameter | Description | Default |
|-----------|-------------|---------|
| `-Files` | File paths (PDF, DOC, XLS, PPT, TXT, CSV) | — |
| `-PrinterName` | Target printer | system default |
| `-DelaySeconds` | Wait between jobs | `4` |
| `-ArchivePrinted` | Move files to `Printed Archive/` | off |
| `-DryRun` | Validate only, skip printing | off |
| `-NoPrompt` | Headless mode, log to console | off |

## Features

- GUI and CLI modes
- Auto-runs in Windows PowerShell 5.1 when launched from PowerShell 7+
- Restores original default printer after batch
- Logs every run to `PS-BatchPrinting-Log.txt`

## License

MIT
