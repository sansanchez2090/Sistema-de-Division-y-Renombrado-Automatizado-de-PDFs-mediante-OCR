# Automatización de Cartas PGN

Aplicación web (Streamlit) que automatiza la preparación de cartas oficiales:

1. **Importa** los destinatarios desde uno o varios Excel.
2. **Divide** un PDF escaneado de cartas (OCR con Tesseract): asigna cada carta a su destinatario y guarda un PDF con su nombre. Cada carta puede tener **una o varias páginas** (hasta 10), siempre que todas las del PDF midan lo mismo.
3. **Reporta** el resultado: seguimiento por persona, cartas por revisar, descarga de los PDFs por lote y un Excel de control.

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
├── lanzador.py             Punto de entrada del ejecutable (también sirve en desarrollo)
├── requirements-empaquetado.txt  Dependencias para construir el ejecutable
├── empaquetado/            Receta y script para construir CartasPGN.exe
├── .env                    Configuración local (NO va a git; se crea desde .env.example)
├── .env.example            Plantilla de configuración
├── requirements.txt        Dependencias de Python
├── Dockerfile              Imagen con Python, Tesseract (spa) y Poppler
├── logo_procuraduria.jpg   Logo del menú lateral
└── src/
    ├── entorno.py          Rutas en desarrollo y en el ejecutable
    └── procesador/
        ├── config.py         Rutas (DIR_DATOS), umbrales de OCR y cruce, encabezados del Excel
        ├── db.py             Esquema SQLite (destinatarios, lotes, páginas), respaldo y vaciado
        ├── excel.py          Lectura de pestañas y encabezados
        ├── destinatarios.py  Carga y recarga de destinatarios
        ├── ocr.py            OCR de la parte superior de cada página y verificación de dependencias
        ├── texto.py          Normalización de nombres e IDs
        ├── matching.py       Cruce difuso de nombres (rapidfuzz)
        ├── lotes.py          Procesamiento de un PDF por cartas de N páginas (reanudable)
        ├── tarea.py          Hilo de procesamiento en segundo plano (progreso, registro, cancelar)
        ├── rematch.py        Reintento de páginas sin coincidencia, sin repetir el OCR
        ├── descargas.py      ZIP por lote con los PDFs OK
        ├── reporte.py        Seguimiento, cartas por revisar y Excel de control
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
| `OCR_PROCESOS`                    | No (automático)               | Cartas que se leen a la vez (OCR en paralelo). Por defecto, la mitad de los núcleos lógicos (máx. 6). `1` = de una en una. |

- Si una variable también está definida en el sistema operativo, **esa tiene prioridad** sobre el `.env`.
- En Windows escribe las rutas con `/` (`C:/poppler/Library/bin`).
- Si tu `.env` es de la versión anterior, puedes borrar las variables `ACS_*`, `LOG_ANALYTICS_WORKSPACE_ID`, `RUTA_PIE_*`, `RUTA_LOGO`, `MAX_POR_*` y `TOPE_ENVIOS`: ya no se usan.

## Ejecución

```bash
streamlit run app.py
```

La app queda en `http://localhost:8501`.

También puedes usar `python lanzador.py`: arranca igual que el ejecutable (abre el navegador sola y evita dos copias). `python lanzador.py --diagnostico` comprueba Tesseract y Poppler.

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

**Procesar lotes PDF.** Sube el PDF escaneado, indica las **Páginas por carta** y pulsa **Iniciar OCR y División**. El proceso corre en segundo plano con barra de progreso, registro de actividad y botón **Cancelar**. Cada carta se asigna a un destinatario y se guarda como un PDF con su nombre en `DIR_DATOS/pdfs_divididos`. Si el PDF ya se había procesado por completo, la app lo avisa y no repite nada.

**Velocidad.** El OCR, que es lo que más tarda, se hace en paralelo: por defecto la app lee **varias cartas a la vez** (la mitad de los núcleos lógicos del equipo, hasta 6; se ajusta con `OCR_PROCESOS`). El resto (asignación, duplicados, escritura de los PDF y base de datos) se sigue haciendo carta por carta y en el orden del PDF, así que el resultado es el mismo que procesando de una en una. En un equipo de 8 hilos, con 4 a la vez, un lote tarda unas 2,5 veces menos. El registro de actividad indica al empezar cuántas cartas se leen a la vez.

**Cartas de varias páginas.** Por defecto cada página es una carta (**Páginas por carta = 1**). Si todas las cartas del PDF tienen la misma longitud (por ejemplo, 2 páginas generadas con combinación de correspondencia desde una plantilla), indica esa cantidad (de 1 a 10):

- El PDF se divide en **bloques de N páginas consecutivas** (1–2, 3–4…) y cada bloque se guarda como **un solo PDF** con todas sus páginas.
- El OCR se hace solo en la **primera página** de cada bloque, que debe contener el encabezado con el nombre del destinatario. Con cartas de 2 páginas el proceso tarda la mitad.
- Sirve también para escaneos **a doble cara**: una carta de una hoja escaneada por ambos lados son 2 páginas.
- Al subir el PDF la app muestra cuántas cartas saldrán (*«120 páginas → 60 cartas de 2 páginas»*). Si el total **no es múltiplo** de N, avisa y permite procesar igual: la última carta queda con las páginas que sobran.
- **Desalineamiento:** si a una carta le falta o le sobra una página, las siguientes quedan corridas y salen sin coincidencia. Con **3 cartas seguidas sin coincidencia** la app avisa; en ese caso revisa también la carta **anterior** a la primera sin coincidencia, que puede haber quedado con una página de otra persona.
- Un PDF ya procesado **no se puede volver a procesar con otra cantidad** de páginas por carta (las personas quedarían duplicadas). Si la cantidad era incorrecta, reinicia la campaña. Con la misma cantidad, el PDF se reanuda donde quedó, como siempre.
- Si tienes cartas de distinta longitud, sepáralas en PDF distintos y procesa cada uno con su cantidad.

**Reintentar páginas sin coincidencia.** Si agregaste personas después de procesar, vuelve a cruzar solo las cartas `SIN_MATCH` con la lista actual, **sin repetir el OCR**. Funciona igual con cartas de varias páginas.

**Descargar los PDFs divididos.** En cada lote, **Preparar ZIP** empaqueta las cartas con coincidencia segura (`OK`) y aparece el botón de descarga. Las cartas por revisar o sin coincidencia no se incluyen. En la lista de lotes, los procesados con varias páginas por carta muestran el número de cartas (por ejemplo, *«60 OK de 60 cartas (2 págs. c/u)»*).

### 2. Reportes

- **Indicadores**: destinatarios en la lista, cartas procesadas, cartas `SIN_MATCH` y cartas por revisar. Con una página por carta, «cartas» y «páginas» son lo mismo.
- **Seguimiento por persona**: una fila por destinatario con ID, nombre, cargo, entidad, correo, **Estado final** (`Carta lista`, `Carta por revisar`, `Sin carta`) y el PDF asignado. Se puede filtrar y descargar lo que se ve.
- **Cartas por revisar manualmente**: las que no se asignaron con certeza, con su rango de páginas (por ejemplo, `5-6`) y el texto leído por el OCR.
- **Excel de control**: con formato (encabezado amarillo institucional, estados en colores, filtros, orientación horizontal) y tres hojas: _Resumen_, _Seguimiento_ y _Por revisar_ (con columnas para anotar «Resuelto» y «Observación»).

### Menú lateral

- **Verificar Dependencias**: comprueba Tesseract (con español) y Poppler.
- **Reiniciar Campaña**: pide confirmación, genera siempre un **reporte final** (si falla, no borra nada), guarda una copia de la base si la casilla está marcada y **borra todo**: destinatarios, lotes y páginas, más el contenido de `pdfs_divididos`, `entrada_pdfs` y `entrada_excel`. Los reportes y las copias **no** se borran. Al terminar ofrece **Descargar reporte final**. Se bloquea mientras haya un proceso en marcha. En bases de datos de la versión anterior, también elimina las tablas del antiguo módulo de correo.

---

## Estados

**Carta (una o varias páginas del PDF)**

| Estado              | Significado                                                                   |
| ------------------- | ----------------------------------------------------------------------------- |
| `OK`                | Asignada con certeza. Es la única que entra en el ZIP de descarga.            |
| `REVISAR`           | Dos destinatarios muy parecidos: revisión manual.                             |
| `DUPLICADO_REVISAR` | Ya existía una carta para esa persona.                                        |
| `SIN_MATCH`         | No se encontró destinatario (hoja en blanco, reverso, nombre ilegible…).      |
| `ERROR`             | Falló el procesamiento de la carta; se reintenta al reprocesar el mismo PDF.  |

**Estado final de la persona**

| Estado              | Significado                                        |
| ------------------- | -------------------------------------------------- |
| `Carta lista`       | Tiene un PDF asignado con coincidencia segura.     |
| `Carta por revisar` | Su página quedó para revisión manual.              |
| `Sin carta`         | Ninguna página se le asignó todavía.               |

---

## Empaquetado como ejecutable

La app se puede distribuir como **CartasPGN.exe** (Windows): una carpeta portable que incluye Python, Streamlit, **Tesseract (con español) y Poppler**. No hace falta instalar nada en el equipo de destino.

### Construir

Requisitos en el equipo que construye: el `venv` del proyecto, Tesseract con `spa` y Poppler instalados (se copian de ahí).

```powershell
venv\Scripts\pip install -r requirements-empaquetado.txt
powershell -ExecutionPolicy Bypass -File empaquetado\construir.ps1
```

Resultado: la carpeta `%USERPROFILE%\CartasPGN_build\dist\CartasPGN\` (~400 MB) y, listo para repartir, `%USERPROFILE%\CartasPGN_build\CartasPGN.zip` (~150 MB). Se construye **fuera de OneDrive** a propósito. Opciones: `-Salida`, `-Tesseract`, `-Poppler`.

El paquete incluye el instructivo de uso para el usuario final (`docs/Instructivo_CartasPGN.pdf`, con capturas de pantalla). Si ese PDF no existe, el script avisa y genera el paquete sin él.

| Archivo                            | Qué hace                                                                                          |
| ---------------------------------- | ------------------------------------------------------------------------------------------------- |
| `lanzador.py`                      | Punto de entrada: arranca Streamlit en `127.0.0.1`, elige puerto libre, evita dos copias y abre el navegador. |
| `src/entorno.py`                   | Rutas en desarrollo y en el ejecutable (recursos, `.env`, carpeta de datos, OCR incluido).          |
| `empaquetado/CartasPGN.spec`       | Receta de PyInstaller (modo carpeta, sin UPX).                                                      |
| `empaquetado/construir.ps1`        | Construcción completa: icono, PyInstaller, copia de Tesseract/Poppler, extras e instructivo, y ZIP. |
| `empaquetado/dependencias_dll.py`  | Copia Tesseract y Poppler con **solo** las DLL que necesitan.                                      |
| `empaquetado/LEEME.txt`            | Instrucciones para el usuario final (se copia junto al .exe).                                       |

### Cómo se comporta el ejecutable

- Doble clic en `CartasPGN.exe`: se abre una consola y, en ~2 segundos, la app en el navegador. **Cerrar la consola detiene la app.**
- Escucha solo en `127.0.0.1` (no es accesible desde otros equipos).
- Si ya está abierta, una segunda ejecución solo abre el navegador.
- Datos por defecto en `%LOCALAPPDATA%\CartasPGN\datos`. Un `.env` junto al `.exe` permite cambiar `DIR_DATOS` u otras variables.
- `CartasPGN.exe --diagnostico [archivo.pdf]` muestra las rutas usadas y comprueba Tesseract (español) y Poppler, sin abrir la interfaz. El botón **Verificar Dependencias** de la app comprueba lo mismo (Tesseract con español, y `pdfinfo` y `pdftoppm` de Poppler). En desarrollo: `python lanzador.py --diagnostico`.

### Notas

- **Antivirus / SmartScreen:** el `.exe` no está firmado, así que algunos antivirus o SmartScreen pueden bloquearlo. Si pasa, hay que autorizarlo o firmarlo con un certificado de la entidad.
- **Licencias:** incluye Tesseract (Apache 2.0) y Poppler (GPL); sus licencias van en `_internal\vendor`. Para uso interno no hay problema; si se distribuye fuera de la entidad, se debe ofrecer el código fuente de Poppler.
- Es solo para Windows. En servidores, Docker sigue siendo la opción recomendada.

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
| Muchas cartas `SIN_MATCH`            | Revisa la calidad del escaneo (300 dpi) y que los nombres del Excel coincidan con los de la carta. Con cartas de varias páginas, revisa que todas midan lo mismo (desalineamiento). |
| «Este PDF ya se procesó con N página(s) por carta» | Usa la misma cantidad que la primera vez o, si era incorrecta, reinicia la campaña. |
| `database is locked`                 | La base debe estar en disco local. Si `DIR_DATOS` es una unidad de red, usa `SQLITE_JOURNAL_MODE=DELETE`.                         |
| Cambié el `.env` y no pasa nada      | Reinicia Streamlit: el `.env` se lee al arrancar.                                                                                 |
