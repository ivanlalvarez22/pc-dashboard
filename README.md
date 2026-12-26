# PC DASH

Dashboard de hardware y diagnostico para Windows (solo lectura).  
Impulsado por [Estero Software](https://instagram.com/estero.soft)

PC DASH **no modifica** BIOS, registro, servicios, drivers ni configuraciones.  
WinSAT formal y WinUtil se usan **aparte** (o como puente opcional al final del scan).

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
`-NoWinUtilPrompt` omite la pregunta final para abrir WinUtil.

---

## WinSAT

PC DASH muestra estos scores en la seccion **WINSAT (ultimo assessment)**.  
Para leerlos sueltos, copia y pega:

```powershell
Get-CimInstance Win32_WinSAT | Select-Object WinSPRLevel, CPUScore, MemoryScore, GraphicsScore, D3DScore, DiskScore
```

```powershell
(Get-CimInstance Win32_WinSAT).WinSPRLevel
(Get-CimInstance Win32_WinSAT).CPUScore
(Get-CimInstance Win32_WinSAT).MemoryScore
(Get-CimInstance Win32_WinSAT).GraphicsScore
(Get-CimInstance Win32_WinSAT).D3DScore
(Get-CimInstance Win32_WinSAT).DiskScore
```

Para volver a medir, PowerShell **Admin**:

```powershell
winsat formal
```

---

## WinUtil

Al terminar el scan, en consola:
- **S** abre WinUtil
- **A** aplica el preset sugerido
- **N** sale

Para abrirlo a mano (PowerShell **Admin**):

```powershell
irm https://christitus.com/win | iex
```

PC DASH no aplica tweaks. El scan solo detecta si `Minimal` / `Standard` ya estan aplicados.
