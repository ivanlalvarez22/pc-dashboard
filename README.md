# PC DASH

Dashboard de hardware y diagnostico para Windows (solo lectura).  
Impulsado por [Estero Software](https://instagram.com/estero.soft)

## Dashboard completo

```powershell
irm "https://raw.githubusercontent.com/ivanlalvarez22/pc-dashboard/main/PC-Dashboard.ps1" | iex
```

## Informe HTML

```powershell
irm "https://raw.githubusercontent.com/ivanlalvarez22/pc-dashboard/main/PC-Dashboard.ps1" -OutFile "$env:TEMP\PC-Dashboard.ps1"; & "$env:TEMP\PC-Dashboard.ps1" -ExportHtml
```

## Informe TXT

```powershell
& "$env:TEMP\PC-Dashboard.ps1" -Export
```

## Quiet / JSON

```powershell
& "$env:TEMP\PC-Dashboard.ps1" -Quiet
```

```powershell
& "$env:TEMP\PC-Dashboard.ps1" -Json
```

## Local

```powershell
powershell -ExecutionPolicy Bypass -File .\PC-Dashboard.ps1
```

```powershell
powershell -ExecutionPolicy Bypass -File .\PC-Dashboard.ps1 -ExportHtml
```

```powershell
powershell -ExecutionPolicy Bypass -File .\PC-Dashboard.ps1 -Full -ExportHtml
```

`-Full` agrega BitLocker, programas de inicio y temps LHM (mas lento).
