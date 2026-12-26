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

## WinSAT (aparte del dashboard)

PC DASH **lee** el ultimo assessment (`Get-CimInstance Win32_WinSAT`) si existe.  
**No** ejecuta el benchmark formal (stress, varios minutos, requiere admin).

### Regenerar el assessment (Admin)

Abrí **PowerShell como Administrador** y corre:

```powershell
winsat formal
```

Cuando termine, lee los scores:

```powershell
Get-CimInstance Win32_WinSAT
```

Luego volvé a correr PC DASH: el informe mostrará CPU / Memoria / Graficos / D3D / Disco y el indice WEI (SPR).

### Solo lectura rapida

```powershell
Get-CimInstance Win32_WinSAT | Select-Object WinSPRLevel, CPUScore, MemoryScore, GraphicsScore, D3DScore, DiskScore
```

---

## WinUtil (puente ligero / opcional)

[Chris Titus Tech WinUtil](https://github.com/ChrisTitusTech/winutil) aplica tweaks, installs y fixes.  
PC DASH **recomienda** un preset segun el score/hallazgos y puede **abrir** WinUtil; no aplica cambios por su cuenta.  
En cada scan **lee** registro y servicios y muestra si los tweaks persistentes de `Minimal` / `Standard` ya estan aplicados.

### Al final del dashboard

Si corre en consola interactiva:
- **S** = abrir WinUtil (GUI)
- **A** = aplicar el preset sugerido en automatico (sin GUI)
- **N** = salir

Preset tipico: `Minimal` (score alto) o `Standard` (pendientes). Evita `Advanced` a ciegas.

### Como aplicar Minimal / Standard (GUI)

1. PowerShell **Admin**: `irm https://christitus.com/win | iex`
2. Pestaña **Tweaks**
3. Botón **Minimal** (o **Standard**) arriba
4. Punto de restauracion (Minimal no lo incluye solo; crealo antes si podes)
5. **Run Tweaks** abajo → esperar
6. Reiniciar si pide → volver a correr PC DASH (el scan detecta los tweaks ya aplicados)

### Atajo automatico (Admin)

```powershell
& ([ScriptBlock]::Create((irm https://christitus.com/win))) -Preset Minimal
```

```powershell
& ([ScriptBlock]::Create((irm https://christitus.com/win))) -Preset Standard
```

Flujo recomendado: **medir (PC DASH) → decidir → aplicar (WinUtil) → volver a medir**.  
Limpieza de disco, borrar temporales y crear el punto de restauracion son acciones de un solo uso: el scan confirma los tweaks que dejan estado fijo en el sistema.
