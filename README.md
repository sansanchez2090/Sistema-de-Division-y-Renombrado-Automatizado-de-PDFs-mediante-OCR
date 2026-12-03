# Automatización de Cartas PGN

Aplicación web (Streamlit) que automatiza la preparación de cartas oficiales:

1. **Importa** los destinatarios desde uno o varios Excel.
2. **Divide** un PDF escaneado de cartas (OCR con Tesseract): asigna cada página a su destinatario y guarda un PDF con su nombre.
3. **Reporta** el resultado: seguimiento por persona, páginas por revisar, descarga de los PDFs por lote y un Excel de control.

Todo el procesamiento es **local**: ninguna carta ni dato sale del equipo o servidor donde corre la app.

> **Cambio de alcance:** el antiguo módulo de **envío de correos** (Azure Communication Services y seguimiento de entrega con Azure Monitor) se **retiró** por completo. La app ya no envía correos ni se conecta a servicios de Azure. La columna _Correo_ del Excel se sigue importando, pero solo como dato informativo.

---

## Contenido

- [Estructura del proyecto](#estructura-del-proyecto)
- [Arquitectura](#arquitectura)
- [Instalación](#instalación)
- [Configuración (`.env`)](#configuración-env)
- [Ejecución](#ejecución)
- [Uso de la aplicación](#uso-de-la-aplicación)
- [Estados](#estados)
- [Empaquetado como ejecutable](#empaquetado-como-ejecutable)
- [Seguridad y datos personales](#seguridad-y-datos-personales)
- [Solución de problemas](#solución-de-problemas)

---

## Estructura del proyecto

```
.
├── app.py                  Interfaz de Streamlit (Procesamiento de archivos · Reportes)
├── .env                    Configuración local (NO va a git; se crea desde .env.example)
├── .env.example            Plantilla de configuración
├── requirements.txt        Dependencias de Python
├── Dockerfile              Imagen con Python, Tesseract (spa) y Poppler
├── logo_procuraduria.jpg   Logo del menú lateral
└── src/
    └── procesador/
        ├── config.py         Rutas (DIR_DATOS), umbrales de OCR y cruce, encabezados del Excel
        ├── db.py             Esquema SQLite (destinatarios, lotes, páginas), respaldo y vaciado
        ├── excel.py          Lectura de pestañas y encabezados
        ├── destinatarios.py  Carga y recarga de destinatarios
        ├── ocr.py            OCR de la parte superior de cada página y verificación de dependencias
        ├── texto.py          Normalización de nombres e IDs
        ├── matching.py       Cruce difuso de nombres (rapidfuzz)
        ├── lotes.py          Procesamiento de un PDF (reanudable)
        ├── tarea.py          Hilo de procesamiento en segundo plano (progreso, registro, cancelar)
        ├── rematch.py        Reintento de páginas sin coincidencia, sin repetir el OCR
        ├── descargas.py      ZIP por lote con los PDFs OK
        ├── reporte.py        Seguimiento, páginas por revisar y Excel de control
        ├── verificacion.py   Completitud del proceso
        └── reinicio.py       Reinicio de campaña (reporte final + vaciado)
```

Los datos que genera la app (base de datos SQLite, PDFs divididos, archivos subidos, reportes y respaldos) se guardan en la carpeta definida por `DIR_DATOS`.

## Arquitectura

```
Navegador ──► Streamlit (app.py)
                 │
                 ├─ src/procesador ── hilo de OCR (TareaProceso) ── Tesseract + Poppler
                 │
                 └─ DIR_DATOS/
                      ├─ proyecto.db          SQLite: destinatarios, lotes, páginas
                      ├─ entrada_excel/       Excel subidos
                      ├─ entrada_pdfs/        PDF escaneados subidos
                      ├─ pdfs_divididos/      Un PDF por destinatario
                      └─ reportes/            Excel de control
```

- El OCR corre en un hilo de fondo: la pantalla no se bloquea y se puede cancelar.
- Si el proceso se interrumpe, al volver a procesar el **mismo PDF** se retoma donde quedó.
- Puede correr en un PC con Windows, en una VM (Linux o Windows) o en Docker.

---

## Instalación

Requisitos: **Python 3.10 o superior**, **Tesseract OCR con el idioma español (`spa`)** y **Poppler**.

### Windows

1. Instala **Python 3.10+** (marca _Add python.exe to PATH_).
2. Instala **Tesseract** (instalador de UB Mannheim) y marca el idioma **Spanish**.
3. Descarga **Poppler para Windows** y descomprímelo (por ejemplo en `C:\poppler`).
4. En PowerShell, dentro de la carpeta del proyecto:

```powershell
python -m venv venv
venv\Scripts\Activate.ps1
pip install -r requirements.txt
Copy-Item .env.example .env
```

Si Tesseract o Poppler no quedaron en el `PATH`, indica sus rutas en el `.env` (`RUTA_TESSERACT`, `RUTA_POPPLER`).

### Ubuntu

```bash
sudo apt update
sudo apt install -y python3 python3-venv python3-pip git \
    tesseract-ocr tesseract-ocr-spa poppler-utils

git clone <URL_DEL_REPOSITORIO> cartas && cd cartas
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
cp .env.example .env
```

### Docker

```bash
docker build -t cartas-pgn .
docker run -p 8501:8501 -e DIR_DATOS=/data -v "$PWD/datos:/data" cartas-pgn
```

La imagen ya incluye Tesseract (con español) y Poppler.

## Configuración (`.env`)

| Variable                          | Obligatoria                   | Descripción                                                                                       |
| --------------------------------- | ----------------------------- | ------------------------------------------------------------------------------------------------- |
| `DIR_DATOS`                       | No (por defecto `.`)          | Carpeta de base de datos, PDFs, archivos subidos, reportes y respaldos. Se crea sola. Disco local. |
| `RUTA_TESSERACT` / `RUTA_POPPLER` | Solo si no están en el `PATH` | Ruta a `tesseract.exe` y a la carpeta `bin` de Poppler.                                           |
| `SQLITE_JOURNAL_MODE`             | No (por defecto `WAL`)        | Cambiar a `DELETE` solo si `DIR_DATOS` está en una unidad de red.                                 |

- Si una variable también está definida en el sistema operativo, **esa tiene prioridad** sobre el `.env`.
- En Windows escribe las rutas con `/` (`C:/poppler/Library/bin`).
- Si tu `.env` es de la versión anterior, puedes borrar las variables `ACS_*`, `LOG_ANALYTICS_WORKSPACE_ID`, `RUTA_PIE_*`, `RUTA_LOGO`, `MAX_POR_*` y `TOPE_ENVIOS`: ya no se usan.

## Ejecución

```bash
streamlit run app.py
```

La app queda en `http://localhost:8501`.

**Como servicio (Ubuntu)**: crea `/etc/systemd/system/cartas.service`:

```ini
[Unit]
Description=Automatizacion de Cartas PGN
After=network.target

[Service]
User=azureuser
WorkingDirectory=/home/azureuser/cartas
ExecStart=/home/azureuser/cartas/venv/bin/streamlit run app.py --server.port 8501 --server.address 127.0.0.1
Restart=on-failure

[Install]
WantedBy=multi-user.target
```

```bash
sudo systemctl daemon-reload
sudo systemctl enable --now cartas
```

En Windows Server puedes usar el Programador de tareas (_al iniciar el sistema_) o NSSM.

**Acceso remoto sin exponerla a internet**: la app no tiene inicio de sesión. Si corre en un servidor, escucha solo en `127.0.0.1` y entra con un túnel (`ssh -L 8501:localhost:8501 usuario@servidor`), una VPN o Azure Bastion. **No abras el puerto 8501 a todo internet.**

---

## Uso de la aplicación

El menú lateral tiene dos secciones: **Procesamiento de archivos** y **Reportes**.

### 1. Procesamiento de archivos

**Carga de Excel maestros.** Sube uno o varios `.xlsx` o `.xlsm` (con macros; las macros no se ejecutan) y elige las pestañas. La fila de encabezados puede estar en cualquiera de las primeras 30 filas. Encabezados reconocidos (sin importar mayúsculas, tildes ni espacios):

| Campo   | Encabezados aceptados          | Obligatorio              |
| ------- | ------------------------------ | ------------------------ |
| ID      | `ID`                           | **Sí**, único por pestaña |
| Nombre  | `Nombre`, `Nombre completo`    | **Sí**                   |
| Correo  | `Correo`, `Correo electrónico` | No (dato informativo)    |
| Cargo   | `Cargo`                        | No                       |
| Entidad | `Entidad`                      | No                       |

Si una pestaña tiene IDs repetidos o vacíos, no se carga y se avisa. Si un nombre ya existe con otro archivo, pestaña o ID, esa persona no se carga y se muestra el detalle. Volver a cargar un Excel **no modifica** a las personas que ya existían.

**Procesar lotes PDF.** Sube el PDF escaneado y pulsa **Iniciar OCR y División**. El proceso corre en segundo plano con barra de progreso, registro de actividad y botón **Cancelar**. Cada página se asigna a un destinatario y se guarda como un PDF con su nombre en `DIR_DATOS/pdfs_divididos`. Si el PDF ya se había procesado por completo, la app lo avisa y no repite nada.

**Reintentar páginas sin coincidencia.** Si agregaste personas después de procesar, vuelve a cruzar solo las páginas `SIN_MATCH` con la lista actual, **sin repetir el OCR**.

**Descargar los PDFs divididos.** En cada lote, **Preparar ZIP** empaqueta las cartas con coincidencia segura (`OK`) y aparece el botón de descarga. Las páginas por revisar o sin coincidencia no se incluyen.

### 2. Reportes

- **Indicadores**: destinatarios en la lista, páginas procesadas, páginas `SIN_MATCH` y páginas por revisar.
- **Seguimiento por persona**: una fila por destinatario con ID, nombre, cargo, entidad, correo, **Estado final** (`Carta lista`, `Carta por revisar`, `Sin carta`) y el PDF asignado. Se puede filtrar y descargar lo que se ve.
- **Páginas por revisar manualmente**: las que no se asignaron con certeza, con el texto leído por el OCR.
- **Excel de control**: con formato (encabezado amarillo institucional, estados en colores, filtros, orientación horizontal) y tres hojas: _Resumen_, _Seguimiento_ y _Por revisar_ (con columnas para anotar «Resuelto» y «Observación»).

### Menú lateral

- **Verificar Dependencias**: comprueba Tesseract (con español) y Poppler.
- **Reiniciar Campaña**: pide confirmación, genera siempre un **reporte final** (si falla, no borra nada), guarda una copia de la base si la casilla está marcada y **borra todo**: destinatarios, lotes y páginas, más el contenido de `pdfs_divididos`, `entrada_pdfs` y `entrada_excel`. Los reportes y las copias **no** se borran. Al terminar ofrece **Descargar reporte final**. Se bloquea mientras haya un proceso en marcha. En bases de datos de la versión anterior, también elimina las tablas del antiguo módulo de correo.

---

## Estados

**Página del PDF**

| Estado              | Significado                                                                   |
| ------------------- | ----------------------------------------------------------------------------- |
| `OK`                | Asignada con certeza. Es la única que entra en el ZIP de descarga.            |
| `REVISAR`           | Dos destinatarios muy parecidos: revisión manual.                             |
| `DUPLICADO_REVISAR` | Ya existía una carta para esa persona.                                        |
| `SIN_MATCH`         | No se encontró destinatario (hoja en blanco, reverso, nombre ilegible…).      |
| `ERROR`             | Falló el procesamiento de la página; se reintenta al reprocesar el mismo PDF. |

**Estado final de la persona**

| Estado              | Significado                                        |
| ------------------- | -------------------------------------------------- |
| `Carta lista`       | Tiene un PDF asignado con coincidencia segura.     |
| `Carta por revisar` | Su página quedó para revisión manual.              |
| `Sin carta`         | Ninguna página se le asignó todavía.               |

---

## Empaquetado como ejecutable

**Estado: viable con ajustes; no implementado todavía.** Resumen del diagnóstico:

- **Herramienta recomendada:** PyInstaller en modo **carpeta** (`--onedir`), con un lanzador que arranca Streamlit (`streamlit.web.bootstrap`) y abre el navegador. Opcionalmente, Inno Setup para generar un instalador.
- **Binarios externos:** Tesseract (con `spa.traineddata`) y Poppler deben ir dentro del paquete, y `RUTA_TESSERACT`/`RUTA_POPPLER` deben resolverse respecto a la carpeta del ejecutable.
- **Ajustes de código necesarios:** resolver las rutas de recursos (logo, `.env`) con una función que contemple `sys._MEIPASS`, y fijar por defecto `DIR_DATOS` a una carpeta escribible (por ejemplo `%LOCALAPPDATA%\CartasPGN`), no a la carpeta de instalación.
- **Riesgos:** tamaño (~300–400 MB con Tesseract y Poppler), falsos positivos de antivirus (más con `--onefile`), puerto 8501 ocupado, y la licencia GPL de Poppler si el paquete se distribuye fuera de la entidad.
- **Alternativas:** Docker (ya disponible) o un paquete portable con Python embebido y un `.bat` de arranque.

---

## Seguridad y datos personales

- **Acceso:** la app no tiene inicio de sesión. Protege el acceso al equipo o servidor (túnel SSH, VPN, Bastion o reglas de red).
- **Datos personales:** `DIR_DATOS` contiene nombres, correos y cartas. Restringe el acceso a esa carpeta y define cuánto tiempo conservas los datos. Si dejas marcada la casilla de copia, _Reiniciar Campaña_ guarda un respaldo (`proyecto_respaldo_*.db`) en `DIR_DATOS`: bórralo cuando ya no haga falta. El reporte final (`reportes/reporte_control_FINAL_*.xlsx`) también contiene datos personales.
- **Una sola instancia:** el estado del procesamiento vive en la memoria del proceso. No ejecutes dos copias de la app sobre los mismos datos.
- **Carpetas sincronizadas:** evita poner `DIR_DATOS` en OneDrive o en unidades de red (SQLite puede bloquearse).

---

## Solución de problemas

| Síntoma                              | Qué revisar                                                                                                                       |
| ------------------------------------ | --------------------------------------------------------------------------------------------------------------------------------- |
| «No se encontró Tesseract / Poppler» | Instálalos y comprueba el `PATH`, o define `RUTA_TESSERACT` / `RUTA_POPPLER` en el `.env`. Usa el botón _Verificar Dependencias_. |
| «Le falta el idioma español (spa)»   | Instala `tesseract-ocr-spa` (Linux) o marca _Spanish_ al instalar Tesseract (Windows).                                            |
| La pestaña del Excel no se carga     | Falta la columna `Nombre`/`Nombre completo` o `ID`, o hay IDs repetidos o vacíos.                                                 |
| Muchas páginas `SIN_MATCH`           | Revisa la calidad del escaneo (300 dpi) y que los nombres del Excel coincidan con los de la carta.                                |
| `database is locked`                 | La base debe estar en disco local. Si `DIR_DATOS` es una unidad de red, usa `SQLITE_JOURNAL_MODE=DELETE`.                         |
| Cambié el `.env` y no pasa nada      | Reinicia Streamlit: el `.env` se lee al arrancar.                                                                                 |
