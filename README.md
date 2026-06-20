# SEC Downloader V0.1

[![Python](https://img.shields.io/badge/python-3.11+-blue.svg)](https://www.python.org/)
[![Platform](https://img.shields.io/badge/platform-Windows-lightgrey.svg)](https://www.microsoft.com/windows)
[![License: Personal](https://img.shields.io/badge/license-personal-orange.svg)](#licencia)

Descarga filings oficiales de la SEC (10-K, 10-Q, 8-K, DEF 14A), extrae las métricas financieras clave y genera informes en Excel y Markdown.

---

## ¿Qué hace?

- **Descarga** documentos oficiales de empresas que cotizan en EE.UU. directamente desde [SEC EDGAR](https://www.sec.gov/edgar)
- **Extrae automáticamente** los datos financieros principales: Revenue, Net Income, Operating Income, Total Assets, Cash, etc.
- **Genera informes** en dos formatos:
  - **Excel** (`.xlsx`) con tabla de métricas por año
  - **Markdown** (`.md`) con resumen, ratios, histórico y gráficos en texto
- **Es interactivo**: preguntas una a una, valida entradas y maneja la configuración
- **Es idempotente**: si ya tienes un filing descargado, no lo vuelve a bajar
- **Es portable**: rutas internas siempre relativas al script, puedes moverlo de carpeta

---

## Tabla de contenidos

1. [Requisitos](#requisitos)
2. [Instalación](#instalación)
3. [Cómo usarlo](#cómo-usarlo)
4. [Comandos disponibles](#comandos-disponibles)
5. [Modo configuración](#modo-configuración)
6. [Informes generados](#informes-generados)
7. [Estructura del proyecto](#estructura-del-proyecto)
8. [Dependencias](#dependencias)
9. [Validación de emails](#validación-de-emails)
10. [Solución de problemas](#solución-de-problemas)
11. [Licencia](#licencia)

---

## Requisitos

- **Windows 10/11** (probado en Windows 11)
- **Python 3.11** o superior
- **Conexión a internet**
- **Un email real** (SEC lo exige en el `User-Agent` para evitar scraping abusivo)

---

## Instalación

### 1. Instala Python

Si no tienes Python 3.11+:

1. Ve a [python.org/downloads](https://www.python.org/downloads/)
2. Descarga la última versión estable
3. **Importante:** marca la casilla **"Add Python to PATH"** durante la instalación
4. Verifica abriendo `cmd` y ejecutando:

```cmd
python --version
```

Debería mostrar `Python 3.11.x` o superior.

### 2. Elige una carpeta para el proyecto

Recomendación: **`C:\sec_script\`** (ruta corta, sin espacios ni tildes).

Crea la carpeta:

```cmd
mkdir C:\sec_script
```

### 3. Clona este repositorio

```cmd
cd C:\sec_script
git clone https://github.com/Rollerdock/SEC-DOWNLOADER-V0.1.git .
```

> **Nota:** el `.` final clona dentro de la carpeta actual en vez de crear una subcarpeta.

Si prefieres descargarlo como ZIP: click en el botón verde **"Code"** → **"Download ZIP"** en GitHub, y extrae el contenido en `C:\sec_script\`.

### 4. Crea el entorno virtual

El proyecto usa un entorno virtual (`venv`) para aislar sus dependencias del Python del sistema.

```cmd
cd C:\sec_script
python -m venv .venv
```

### 5. Instala las dependencias

```cmd
.venv\Scripts\pip install --upgrade pip
.venv\Scripts\pip install -r requirements.txt
```

Las dependencias son:
- `requests` (peticiones HTTP a SEC EDGAR)
- `openpyxl` (generar el Excel `.xlsx`)

> **¿Quieres saltarte los pasos 4 y 5?** Al ejecutar el script por primera vez, detecta si faltan dependencias y te las instala automáticamente. Aun así se recomienda crearlo manualmente para tener un control fino.

### 6. Verifica la instalación

```cmd
.venv\Scripts\python sec.py --one-shot AAPL
```

Si todo va bien, debería:
- Mostrar el panel de inicio con tu `User-Agent` y carpeta de descargas
- Descargar el último 10-K de Apple
- Salir limpiamente

### 7. (Opcional) Crea un acceso directo en el escritorio

Crea un archivo `C:\Users\<tu-usuario>\Desktop\SEC Filings.bat` con este contenido:

```bat
@echo off
title SEC Filings Downloader
cd /D "C:\sec_script"
if errorlevel 1 (
  echo No se encontro C:\sec_script
  pause
  exit /b 1
)
".venv\Scripts\python.exe" sec.py %*
```

Ahora puedes hacer **doble clic** en `SEC Filings.bat` desde el escritorio para arrancar el programa.

---

## Cómo usarlo

### Arranque

**Doble clic** en `SEC Filings.bat` del escritorio, o desde `cmd`:

```cmd
cd C:\sec_script
.venv\Scripts\python sec.py
```

Verás:

```
============================================================
  SEC Filings Downloader - Modo interactivo
============================================================
  UA: Investor jasplleida@gmail.com
  Out: C:\Users\jaspl\Documents\INVERSIÓN\SCRIPT\sec_data
  Escribe AYUDA para ver comandos.

────────────────────────────────────────────────────────────
  Recientes: MSFT, AAPL
  Comandos: SALIR | CONFIG | AYUDA
  Ticker: _
```

### Flujo paso a paso

1. **Escribe un ticker** (ej. `AAPL`, `MSFT`, `NVDA`) y pulsa Enter.
2. **Elige los documentos** que quieres descargar:
   ```
   Documentos disponibles: [10-K, 10-Q, 8-K, DEF 14A]
   Atajos: 10k 10q 8k | todos | Enter para usar default (10-K 10-Q)
   Documentos: 10-K, 10-Q
   ```
3. **Elige el periodo**:
   ```
   Periodo. Ejemplos:
      2026            (solo 2026)
      2020 to 2024      (rango)
      2020-2024         (rango, otra forma)
      5y                (últimos 5 años: 2022 a 2026)
      1q                (año en curso)
      Enter             (default: últimos 5 años)
   Periodo: 5y
   ```
4. **Espera la descarga** con barra de progreso y tiempo estimado:
   ```
   [████████████████░░░░░░░░░░░] 8/20 ✅ 10-K 2024-11-01 (1469 KB)  ETA: 0s
   ```
5. **Revisa el resumen inmediato** con revenue, net income, etc.
6. **Exporta el informe** cuando te lo pregunte:
   ```
   📤 Exportar informe? (e=Excel + Markdown, m=solo Markdown, n=no)
   [e/m/n]: e
   ✓ Excel:  C:\sec_script\sec_data\AAPL\AAPL_resumen.xlsx
   ✓ Markdown: C:\sec_script\sec_data\AAPL\AAPL_reporte.md
   ```

### Modo no interactivo (rápido)

Para descargar de un ticker sin entrar al menú:

```cmd
.venv\Scripts\python sec.py --one-shot AAPL
```

---

## Comandos disponibles

| Comando | Acción |
|---|---|
| `TICKER` | descargar ese ticker |
| `SALIR` / `Q` | cerrar el programa |
| `CONFIG` | entrar en modo configuración |
| `AYUDA` / `?` | mostrar la ayuda integrada |

### Formato de documentos

| Entrada | Significado |
|---|---|
| `10-K, 10-Q, 8-K, DEF 14A` | separados por coma o espacio |
| `10K` / `10k` / `annual` | alias para 10-K |
| `10Q` / `10q` / `quarterly` | alias para 10-Q |
| `8K` / `8k` / `current` | alias para 8-K |
| `DEF` / `proxy` | alias para DEF 14A |
| `todos` / `all` / `*` | todos los formularios |
| `Enter` (vacío) | usar la configuración por defecto |

### Formato de periodo

| Entrada | Significado |
|---|---|
| `2024` | solo el año 2024 |
| `2020 to 2024` | rango 2020-2024 |
| `2020-2024` | rango (sintaxis alternativa) |
| `5y` / `5a` | últimos 5 años |
| `1q` | año en curso |
| `Enter` | default (5 últimos años) |

---

## Modo configuración

Escribe `CONFIG` en el prompt principal. Verás un panel con 4 opciones:

```
┌─ Configuración actual ──────────────────────────────────
│ 1. User-Agent:    Investor jasplleida@gmail.com
│ 2. Carpeta datos: C:\Users\jaspl\Documents\INVERSIÓN\SCRIPT\sec_data
│ 3. Forms default: 10-K, 10-Q
│ 4. Años default:  5
│
│ Comandos: numero para editar | ENTER para volver
└──────────────────────────────────────────────────────────
```

### 1. User-Agent

**Formato:** `Nombre Apellido email@dominio.com` o solo `email@dominio.com`

- El email siempre se guarda en minúsculas
- Se valida el formato con regex
- Se rechazan placeholders tipo `tu@email.com`, `example.com`, `tucorreo@gmail.com`

### 2. Carpeta datos

- Escribe la ruta **absoluta** (ej. `D:\datos\sec`) o **relativa** (se resuelve desde la carpeta del script)
- Escribe `.` para volver a la carpeta por defecto
- Enter vacío mantiene la actual

### 3. Forms default

Lista de formularios por defecto cuando pulsas Enter en el prompt de documentos.

### 4. Años default

Años hacia atrás por defecto cuando pulsas Enter en el prompt de periodo.

---

## Informes generados

### Excel (`TICKER_resumen.xlsx`)

Una hoja con:
- Cabecera con el ticker y la fecha de generación
- Tabla con: año, formulario, fecha filing, revenue, net income, operating income, total assets, cash

### Markdown (`TICKER_reporte.md`)

Informe visual con:
- **Resumen del último año fiscal completo** (10-K más reciente)
- **Variación YoY** de revenue, net income, etc.
- **Ratios**: Deuda/Activos, Margen neto, Margen operativo
- **Histórico anual** (un 10-K por año)
- **Gráficos de barras en texto**: revenue, net income, margen neto
- **Lista de filings** descargados

Ejemplo de un Markdown generado:

```markdown
# AAPL - Reporte financiero

_Generado: 2026-06-20 08:57_

## Último año fiscal completo (10-K)

**2025** (filing 2025)

| Métrica | Valor | vs año anterior |
|---|---:|---:|
| **Revenue** | **$416.16B** | +6.4% |
| **Beneficio neto** | **$112.01B** | +19.5% |
| Operating income | $133.05B | +8.0% |
| Caja | $35.93B | +20.0% |

### Ratios clave

- **Deuda/Activos**: 79.5%
- **Margen neto**: 26.92%
- **Margen operativo**: 31.97%
```

---

## Estructura del proyecto

```
C:\sec_script\
├── sec.py                   # script principal
├── sec.bat                  # lanzador
├── sec_downloader.py        # cliente HTTP para EDGAR
├── extract_filings.py       # extractor de texto y métricas
├── run_pipeline.py          # pipeline programático (sin UI)
├── sec_ui.py                # UI alternativa con menús (experimental)
├── requirements.txt         # dependencias
├── .gitignore               # exclusiones de git
├── README.md                # este archivo
├── docs\
│   └── USO.md              # manual de uso detallado
├── .venv\                   # entorno virtual (ignorado en git)
├── .sec_config.json         # configuración persistente (ignorado)
├── .sec_history             # historial de tickers (ignorado)
└── sec_data\                # DATOS DESCARGADOS (ignorado en git)
    ├── AAPL\
    │   ├── 10-K\2025\...   # filings descargados
    │   ├── 10-Q\...
    │   ├── AAPL_resumen.xlsx
    │   ├── AAPL_reporte.md
    │   └── summary.json
    ├── MSFT\
    └── ...
```

---

## Dependencias

Solo dos librerías externas:

| Librería | Versión | Para qué |
|---|---|---|
| `requests` | >= 2.28 | peticiones HTTP a SEC EDGAR |
| `openpyxl` | >= 3.0 | generar el Excel `.xlsx` |

### ¿Por qué venv?

`venv` aísla las dependencias del proyecto del Python del sistema:

- Evita conflictos con otras librerías
- Hace el proyecto reproducible (puedes recrearlo en otro PC con el mismo `requirements.txt`)
- Cumple con PEP 668 (no se puede instalar globalmente en Python gestionado por `uv`)

### Reinstalar dependencias

Si algo va mal o cambias de PC:

```cmd
cd C:\sec_script
.venv\Scripts\pip install -r requirements.txt
```

### Instalación automática

Si ejecutas `sec.py` sin las dependencias instaladas, el propio script las detecta y te pregunta si quieres instalarlas. Si dices "S" (o estás en modo piped/one-shot), las instala y se reinicia automáticamente.

---

## Validación de emails

SEC exige un `User-Agent` con un email real. El script lo valida:

- **Formato correcto**: `usuario@dominio.ext` (regex)
- **No placeholders**: rechaza `example.com`, `tu@email.com`, `tucorreo@gmail.com`
- **Siempre minúsculas**: aunque escribas `MICORREO@GMAIL.COM`, se guarda como `micorreo@gmail.com`
- **El nombre se preserva**: `Mi Nombre MICORREO@GMAIL.COM` → `Mi Nombre micorreo@gmail.com`

---

## Solución de problemas

### "El sistema no puede encontrar la ruta especificada"

Estás ejecutando el script desde una carpeta donde no existe `.venv\Scripts\python.exe`.

**Solución:** doble clic en `SEC Filings.bat` del escritorio, o:

```cmd
cd C:\sec_script
.venv\Scripts\python sec.py
```

### "ModuleNotFoundError: No module named 'requests'"

El venv no tiene las dependencias.

**Solución:**

```cmd
cd C:\sec_script
.venv\Scripts\pip install -r requirements.txt
```

### "403 Forbidden" de SEC

Tu `User-Agent` no es válido o tu IP está bloqueada temporalmente.

**Solución:** entra a `CONFIG` y revisa que el email sea real (no `example.com`).

### "No hay información para ese periodo"

El ticker no tiene filings en ese rango. Prueba otro año o verifica que el ticker sea correcto (algunos ETFs internacionales y ADRs no aparecen en EDGAR).

### "Ticker no existe en SEC"

El script valida el ticker antes de descargar. Si SEC no lo encuentra, es que no cotiza allí.

### Emojis raros en la terminal

El `cmd` clásico de Windows no soporta UTF-8 bien. Usa **Windows Terminal** (gratis en Microsoft Store) o **PowerShell** con `chcp 65001` antes de lanzar el script.

### Las descargas se saltan como "(ya existe)"

Es el comportamiento normal: el script es idempotente. Si quieres re-descargar, borra los archivos `.htm` manualmente o la carpeta del ticker en `sec_data\`.

### Quería otro email pero el programa dice "Email no apropiado"

El validador rechaza dominios placeholder. Usa un email real (Gmail, Outlook, ProtonMail, tu dominio propio, etc.).

---

## Mover el proyecto a otra carpeta

1. Mueve la carpeta `C:\sec_script\` a la nueva ubicación (ej. `D:\herramientas\sec\`)
2. Edita `SEC Filings.bat` del escritorio y cambia `cd /D "C:\sec_script"` por la nueva ruta
3. **No hace falta tocar nada más** del script — todas las rutas internas son relativas

---

## Licencia

Uso personal. No distribuir sin permiso del autor.
