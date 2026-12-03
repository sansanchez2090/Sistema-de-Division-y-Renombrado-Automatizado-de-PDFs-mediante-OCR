# Automatización de Cartas PGN

Aplicación web (Streamlit) que automatiza el trámite de cartas oficiales:

1. **Importa** los destinatarios desde uno o varios Excel.
2. **Divide** un PDF escaneado de cartas (OCR con Tesseract), asignando cada página a su destinatario y nombrando el PDF con su nombre.
3. **Envía** a cada destinatario su carta como adjunto, por correo, usando **Azure Communication Services (ACS)**, con asunto y cuerpo editables y un pie de página corporativo fijo.
4. **Audita** todo el proceso: monitoreo en pantalla y Excel de control.

Está pensada para correr en una **máquina virtual de Azure**, donde también quedan guardados los PDFs generados.

---

## Contenido

- [Estructura del proyecto](#estructura-del-proyecto)
- [Arquitectura en Azure](#arquitectura-en-azure)
- [Paso 1. Preparar Azure Communication Services](#paso-1-preparar-azure-communication-services)
- [Paso 1b. Seguimiento de entrega (Azure Monitor)](#paso-1b-seguimiento-de-entrega-azure-monitor)
- [Paso 2. Preparar la VM](#paso-2-preparar-la-vm)
- [Paso 3. Configuración (`.env`)](#paso-3-configuración-env)
- [Paso 4. Ejecutar](#paso-4-ejecutar)
- [Uso de la aplicación](#uso-de-la-aplicación)
- [Estados](#estados)
- [Pruebas](#pruebas)
- [Seguridad y datos personales](#seguridad-y-datos-personales)
- [Solución de problemas](#solución-de-problemas)

---

## Estructura del proyecto

```
.
├── app.py                  Interfaz de Streamlit
├── .env                    Configuración y secretos (NO va a git; se crea desde .env.example)
├── .env.example            Plantilla de configuración
├── requirements.txt        Dependencias de Python
├── pie_pagina.html         Pie de página corporativo (HTML)
├── pie_pagina.txt          Pie de página corporativo (texto plano)
├── logo_procuraduria.jpg   Logo (menú lateral y pie del correo)
└── src/
    ├── procesador/         Lectura de Excel, OCR, cruce de nombres, reportes, base de datos
    ├── envios/             Envío de correos por ACS (plantilla, lotes, tope, reintentos)
    └── tests/              Pruebas automáticas
```

Los datos que genera la app (base de datos SQLite, PDFs divididos, PDFs subidos, reportes y respaldos) se guardan en la carpeta definida por `DIR_DATOS`.

## Arquitectura en Azure

```
Usuario ──(SSH / Bastion / VPN)──► VM de Azure ──► Azure Communication Services (Email)
                                    │                         │
                                    │                         └─► Correo con la carta (PDF) adjunta
                                    │                         └─► Logs de entrega ──► Log Analytics ──┐
                                    │                                                                   │
                                    ├─ Streamlit (app.py) ◄── identidad administrada (solo lectura) ────┘
                                    ├─ Tesseract + Poppler (OCR local)
                                    └─ Disco local: DIR_DATOS (SQLite + PDFs + reportes)
```

- El OCR corre **dentro de la VM**; ninguna carta sale a servicios externos, salvo el correo final a cada destinatario.
- El envío corre en segundo plano (hilo), por lo que la pantalla no se bloquea.
- La base de datos es una **cola persistente**: si la app se reinicia, no se pierde el avance ni se reenvía a quien ya recibió su carta.

---

## Paso 1. Preparar Azure Communication Services

Se hace una sola vez, en el portal de Azure.

1. Crea un recurso **Communication Services**.
2. Crea un recurso **Email Communication Services** y agrégale un dominio:
   - **Dominio administrado por Azure** (`xxxx.azurecomm.net`): rápido, útil para pruebas, con cuotas bajas.
   - **Dominio personalizado** (recomendado en producción): requiere agregar registros DNS (SPF y DKIM) para verificarlo. Mejora la entrega y reduce el riesgo de spam.
3. En el recurso de Communication Services, conecta el dominio: **Email → Domains → Connect domain**.
4. Copia dos datos:
   - La **cadena de conexión**: _Communication Services → Keys → Connection string_.
   - La **dirección remitente (MailFrom)** del dominio, por ejemplo `DoNotReply@tu-dominio.com`.
5. Revisa las **cuotas de envío** de tu suscripción (por minuto y por hora) en la documentación de ACS y el portal. Ajusta con ellas `MAX_POR_MINUTO`, `MAX_POR_HORA` y `TOPE_ENVIOS` (ver [`.env`](#paso-3-configuración-env)).

> **Adjuntos en línea (logo):** el logo del pie viaja como imagen adjunta dentro de cada correo. Microsoft marca esta función de ACS como _preview_. Pruébala enviándote un correo antes de la campaña real.

## Paso 1b. Seguimiento de entrega (Azure Monitor)

`ENVIADO` solo significa que ACS aceptó el correo. Para saber si **llegó o rebotó** la app consulta los registros de entrega de ACS en Log Analytics. Es opcional: sin esto la app funciona igual, pero la pestaña _Rebotes y Reporte final_ mostrará los envíos como «Enviado, sin confirmar». Se hace una sola vez:

1. Crea (o reutiliza) un **Log Analytics workspace**.
2. En el recurso de **Communication Services → Monitoring → Diagnostic settings → Add diagnostic setting**, marca la categoría **Email Status Update** (opcional: _Email Send Mail_), y elige _Send to Log Analytics workspace_ con el workspace del punto 1.
3. En la VM, activa la **identidad administrada asignada por el sistema** (_VM → Identity → System assigned → On_).
4. En el **workspace**, _Access control (IAM) → Add role assignment_: rol **Log Analytics Reader** para esa identidad.
5. Copia el **Workspace ID** (_Log Analytics workspace → Overview_) y ponlo en el `.env` como `LOG_ANALYTICS_WORKSPACE_ID`.

Notas:

- Los registros solo existen para correos enviados **después** de activar el diagnóstico, y pueden tardar varios minutos en aparecer.
- **Prueba única de rebote:** antes de la campaña, envía un correo a una dirección inexistente de un dominio válido y confirma que aparece como «Rebotado» en la pestaña. Así compruebas toda la cadena.
- **«Entregado» significa que el servidor del destinatario aceptó el correo**, no que llegó a la bandeja de entrada ni que lo leyeron.
- Desde la VM, la autenticación usa `DefaultAzureCredential`; en un equipo de desarrollo funcionará con `az login`.

## Paso 2. Preparar la VM

Requisitos: **Python 3.11 o superior**, **Tesseract OCR con el idioma español (`spa`)** y **Poppler**.

### Ubuntu

```bash
sudo apt update
sudo apt install -y python3 python3-venv python3-pip git \
    tesseract-ocr tesseract-ocr-spa poppler-utils

git clone <URL_DE_TU_REPOSITORIO> cartas && cd cartas
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

### Windows Server

1. Instala **Python 3.11+** (marca _Add python.exe to PATH_).
2. Instala **Tesseract** (instalador de UB Mannheim). Durante la instalación, marca el idioma **Spanish**.
3. Descarga **Poppler para Windows** y descomprímelo (por ejemplo en `C:\poppler`).
4. En PowerShell, dentro de la carpeta del proyecto:

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

Si Tesseract o Poppler no quedaron en el `PATH`, indica sus rutas en el `.env` (`RUTA_TESSERACT`, `RUTA_POPPLER`).

## Paso 3. Configuración (`.env`)

Toda la configuración va en un archivo `.env` en la raíz del proyecto. Se crea a partir de la plantilla:

```bash
cp .env.example .env        # Linux
chmod 600 .env              # solo tu usuario puede leerlo
```

```powershell
Copy-Item .env.example .env # Windows
```

| Variable                          | Obligatoria                        | Descripción                                                                                                                                                           |
| --------------------------------- | ---------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `DIR_DATOS`                       | No (por defecto `.`)               | Carpeta donde se guardan base de datos, PDFs, reportes y respaldos. Se crea sola. Debe ser disco local.                                                               |
| `ACS_CONNECTION_STRING`           | **Sí** (para enviar)               | Cadena de conexión de Communication Services.                                                                                                                         |
| `ACS_REMITENTE`                   | **Sí** (para enviar)               | Dirección MailFrom de un dominio verificado.                                                                                                                          |
| `RUTA_PIE_HTML` / `RUTA_PIE_TXT`  | No                                 | Archivos del pie corporativo. Por defecto `pie_pagina.html` y `pie_pagina.txt`. Si faltan, **no se envía nada**.                                                      |
| `RUTA_LOGO`                       | No                                 | Logo adjunto en línea en el pie. Por defecto `logo_procuraduria.jpg`.                                                                                                 |
| `LOG_ANALYTICS_WORKSPACE_ID`      | No                                 | ID del workspace de Log Analytics para el seguimiento de entrega (ver [Paso 1b](#paso-1b-seguimiento-de-entrega-azure-monitor)). Sin él no se consulta Azure Monitor. |
| `MAX_POR_MINUTO`                  | No (por defecto `30`)              | Ritmo máximo de salida, en correos por minuto. Ajústalo a tu cuota de ACS.                                                                                            |
| `MAX_POR_HORA`                    | No (por defecto `0` = sin control) | Cuota por hora de ACS, en ventana móvil de 60 minutos.                                                                                                                |
| `TOPE_ENVIOS`                     | No (por defecto `100`)             | Tope de correos por ejecución del botón de envío (editable en pantalla).                                                                                              |
| `RUTA_TESSERACT` / `RUTA_POPPLER` | Solo si no están en el `PATH`      | Rutas a los programas de OCR.                                                                                                                                         |
| `SQLITE_JOURNAL_MODE`             | No (por defecto `WAL`)             | Solo cambiar a `DELETE` si `DIR_DATOS` está en una unidad de red.                                                                                                     |

Notas:

- Si una variable también está definida en el sistema operativo, **esa tiene prioridad** sobre el `.env`.
- En Windows escribe las rutas con `/` (`C:/poppler/Library/bin`).
- Sin las variables de ACS la app abre y procesa PDFs con normalidad, pero al pulsar el envío avisa de que faltan.
- El `.env` contiene la clave de Azure: no lo subas a git ni lo compartas. Ya está incluido en el `.gitignore`.

## Paso 4. Ejecutar

```bash
streamlit run app.py
```

Por defecto la app queda en `http://localhost:8501`.

### Dejarla como servicio (Ubuntu)

Crea `/etc/systemd/system/cartas.service`:

```ini
[Unit]
Description=Automatizacion de Cartas PGN
After=network.target

[Service]
User=azureuser
WorkingDirectory=/home/azureuser/cartas
ExecStart=/home/azureuser/cartas/.venv/bin/streamlit run app.py --server.port 8501 --server.address 127.0.0.1
Restart=on-failure

[Install]
WantedBy=multi-user.target
```

```bash
sudo systemctl daemon-reload
sudo systemctl enable --now cartas
```

En Windows Server puedes usar el Programador de tareas (_al iniciar el sistema_) o una herramienta como NSSM.

### Cómo entrar sin exponerla a internet

La aplicación **no tiene inicio de sesión**: cualquiera que llegue a la pantalla puede enviar correos. Por eso el ejemplo anterior escucha solo en `127.0.0.1`. Entra mediante un túnel:

```bash
ssh -L 8501:localhost:8501 azureuser@IP_DE_LA_VM
# y abre http://localhost:8501 en tu navegador
```

Alternativas: Azure Bastion, una VPN, o restringir el puerto 8501 en el grupo de seguridad de red (NSG) a las IPs de tu entidad. **No abras el puerto 8501 a todo internet.**

---

## Uso de la aplicación

El menú lateral tiene tres secciones. **Nada se envía hasta que pulses el botón «Iniciar envío masivo»**: procesar PDFs o cargar Excel nunca manda correos.

### 1. Procesamiento de archivos

**Carga de Excel maestros.** Sube uno o varios `.xlsx` o `.xlsm` (con macros; las macros no se ejecutan) y elige las pestañas. La fila de encabezados puede estar en cualquiera de las primeras 30 filas. Los encabezados reconocidos (sin importar mayúsculas, tildes ni espacios):

| Campo   | Encabezados aceptados          | Obligatorio                                                        |
| ------- | ------------------------------ | ------------------------------------------------------------------ |
| ID      | `ID`                           | **Sí**, único por pestaña. Es el número de radicado (`{radicado}`) |
| Nombre  | `Nombre`, `Nombre completo`    | **Sí**                                                             |
| Correo  | `Correo`, `Correo electrónico` | Para enviar (sin correo → `SIN_CORREO`)                            |
| Cargo   | `Cargo`                        | No                                                                 |
| Entidad | `Entidad`                      | No                                                                 |

Si una pestaña tiene IDs repetidos o vacíos, no se carga y se avisa. Si dos filas tienen el mismo nombre, la app lo avisa al terminar la carga. Una carga normal **no modifica** a las personas ya existentes: para cambiar un correo usa _Actualizar correos_. Si hay `Nombre` y `Nombre completo`, se usa `Nombre completo`.

**Avisos al cargar.** Al terminar la carga, la app avisa cuántas personas del Excel no tienen un correo válido (y las lista). Si **ninguna** fila de una pestaña tiene correo válido, avisa que probablemente el encabezado no se reconoció (debe ser `Correo` o `Correo electrónico`). Conviene corregirlo **antes** de procesar los PDFs.

**Actualizar correos de personas ya cargadas.** Si descubres correos mal escritos o faltantes después de cargar, no hace falta reiniciar la campaña. En la sección _Actualizar correos_, sube el Excel corregido y pulsa **Revisar cambios**: la app muestra una vista previa (correo actual → nuevo, estado del envío y qué pasará) sin escribir nada. Al pulsar **Aplicar actualización**:

- Solo cambia el **correo**. No agrega personas, no cambia nombres, no borra nada, y una celda de correo vacía en el Excel **no** borra el correo existente.
- La persona se reconoce por su **nombre** (no importa cómo se llame el archivo), y su **ID** debe coincidir con el de la base; si no coincide, se ignora y se avisa, para no asignar un correo a otra persona.
- Si su envío estaba `SIN_CORREO` o `FALLIDO`, vuelve a la cola y saldrá en el próximo envío.
- Si **ya se le envió** (`ENVIADO`), solo se actualiza el dato: **no se reenvía** automáticamente. En la tabla de envíos queda el registro de a qué dirección salió. Los `INCIERTO` tampoco se tocan.
- No se puede aplicar mientras hay un envío en curso.

**Procesar lotes PDF.** Sube el PDF escaneado y pulsa **Iniciar OCR y División**. El proceso corre en segundo plano con barra de progreso y registro. Cada página se asigna a un destinatario y se guarda como un PDF con su nombre, dentro de `DIR_DATOS/pdfs_divididos`. Si el proceso se interrumpe, al volver a procesar el **mismo PDF** continúa donde quedó; si ya estaba completo, la app muestra el aviso «PDF ya procesado». Si agregaste personas al Excel después, usa **Reintentar páginas sin coincidencia**: vuelve a cruzar solo las páginas `SIN_MATCH` con la lista actual, **sin repetir el OCR**.

**Descargar los PDFs divididos.** Al final de esa pestaña hay una lista de lotes. En cada uno, **Preparar ZIP** empaqueta las cartas con coincidencia segura (`OK`) y aparece el botón de descarga. Es un ZIP por lote para que los archivos no sean enormes; así puedes guardar una copia fuera de la VM. Las páginas por revisar o sin coincidencia no se incluyen.

### 2. Envío masivo de correos

1. Escribe el **asunto** y el **cuerpo**. Puedes usar los campos `{nombre}`, `{cargo}`, `{entidad}` y `{radicado}` (el radicado es el **ID** del Excel; `{id}` es equivalente). La pantalla avisa si escribes un campo que no existe.
2. Revisa la **vista previa**: usa datos reales del primer destinatario y es exactamente lo que se enviará. El pie de página corporativo es fijo.
3. Define el **tope de envíos** de esta ejecución.
4. Pulsa **Iniciar envío masivo**. Es la única acción que envía correos reales.

**Cómo se limita el envío.** Hay tres controles, que actúan a la vez:

| Control                | Qué hace                                                                                                                                                                                                           | Se configura con                     |
| ---------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ | ------------------------------------ |
| **Ritmo por minuto**   | Espacia los correos dentro de una ejecución (con 5 por minuto sale uno cada 12 segundos).                                                                                                                          | `MAX_POR_MINUTO`                     |
| **Cuota por hora**     | Ventana móvil de 60 minutos: cuenta los correos `ENVIADO` de la última hora y **nunca deja pasar de la cuota, aunque pulses el botón varias veces**. Si se agota, la pantalla indica a qué hora se libera un cupo. | `MAX_POR_HORA`                       |
| **Tope por ejecución** | Máximo de correos que salen cada vez que pulsas el botón.                                                                                                                                                          | `TOPE_ENVIOS` o el campo en pantalla |

Se aplica siempre el más restrictivo. Lo que no alcance a salir queda **pendiente** y sale en la siguiente ejecución, así que una campaña grande se reparte pulsando el botón de nuevo cuando haya cupo. Las cartas sin correo no gastan cupo. Como `ENVIADO` solo cuenta los correos que ACS aceptó, un envío fallido no se descuenta de la cuota por hora de la app aunque ACS pudiera contarlo: deja un pequeño margen.

Ejemplo con la cuota actual (5 por minuto, 10 por hora): `MAX_POR_MINUTO=5`, `MAX_POR_HORA=10`. Un clic envía hasta 10 correos en unos 2 minutos; el siguiente clic queda bloqueado hasta que pase la hora.

**Solo se envían las cartas con coincidencia segura (`OK`).** Las ambiguas, duplicadas o sin coincidencia nunca salen solas: se revisan a mano.

Para evitar caer en spam: usa un dominio propio verificado (SPF/DKIM), aumenta el volumen de forma gradual y procura adjuntos y logo livianos.

### 3. Monitoreo y reportes

Tiene tres pestañas:

- **Procesamiento y OCR**: indicadores del OCR y las páginas por revisar (no asignadas con certeza, por eso no aparecen en la tabla por persona).
- **Envío masivo de correos**: estado de los envíos en vivo, con el error de cada uno, y los botones **Reintentar FALLIDOS** y **Reintentar INCIERTOS** (este último puede duplicar un correo; ver [Estados](#estados)).
- **Rebotes y Reporte final**: indicadores de **personas** (destinatarios, alcanzadas = al menos un correo entregado, sin alcanzar, sin enviar) y de **correos** (enviados, entregados, sin confirmar, rebotados/suprimidos, spam/cuarentena), tabla de entregas con motivo y código SMTP (filtro _Solo problemas / Todos / Entregados_), botón **Sincronizar ahora** con la hora de la última sincronización, y el **Excel de control**.

La tabla de seguimiento (en pantalla y en el Excel) tiene **una fila por correo**: si una persona tiene dos direcciones, aparece dos veces, cada una con su propio **Estado final**, y así se ve cuál llegó y cuál rebotó, con estos valores: `Entregado`, `Rebotado`, `Suprimido`, `Spam/Cuarentena`, `Enviado (sin confirmar)` y los estados previos al envío (`Pendiente`, `Sin correo`, `Fallido`, `Incierto`…). Se puede filtrar y descargar exactamente lo que se ve. La sincronización con Azure Monitor se hace sola al abrir la pestaña (máximo una vez cada 2 minutos) y antes de generar el Excel; si falla, el resto de la app sigue funcionando y se muestra el motivo.

**Reenviar a quienes no recibieron su carta**: en la misma pestaña aparecen las personas a las que se envió pero **ningún correo llegó** y que ya tienen un correo nuevo (cargado con _Actualizar correos_). **Reenviar** quita las direcciones que rebotaron y devuelve la carta a la cola; luego se pulsa _Iniciar envío masivo_. Quien tiene al menos un correo entregado no aparece. Las personas que rebotaron y aún no tienen correo nuevo se avisan aparte.

**Excel de control**: con formato (encabezado amarillo institucional, estados en colores, filtros, horizontal) y tres hojas: _Resumen_ (indicadores y hora de la última sincronización), _Seguimiento_ y _Por revisar_ (con columnas para anotar «Resuelto» y «Observación»).

### Menú lateral

- **Verificar Dependencias**: comprueba Tesseract (con español) y Poppler.
- **Reiniciar Campaña**: abre una ventana de confirmación (los clics repetidos no hacen nada más). Al confirmar: sincroniza con ACS, genera siempre un **reporte final** (el Excel de control, que sirve de constancia), guarda una copia de la base si la casilla _«Guardar copia de la base de datos al reiniciar»_ está marcada, y **borra todo**: destinatarios, páginas, envíos y entregas, más el contenido de `pdfs_divididos`, `entrada_pdfs` y `entrada_excel`. Los reportes y las copias de la base **no** se borran. Cuando termina, la misma ventana ofrece **Descargar reporte final** para que lo guardes fuera de la VM. Se bloquea mientras haya un proceso en marcha.
  - **Cuidado:** reiniciar borra también el registro de quién ya recibió su carta. No lo uses a mitad de una campaña con correos ya enviados.
  - El programa no vuelve a leer ni el reporte final ni la copia de la base: son solo para consulta y auditoría de las personas.

---

## Estados

**Página del PDF**

| Estado              | Significado                                                                   |
| ------------------- | ----------------------------------------------------------------------------- |
| `OK`                | Asignada con certeza. Es la única que puede enviarse.                         |
| `REVISAR`           | Dos destinatarios muy parecidos: revisión manual.                             |
| `DUPLICADO_REVISAR` | Ya existía una carta para esa persona.                                        |
| `SIN_MATCH`         | No se encontró destinatario (hoja en blanco, reverso, nombre ilegible…).      |
| `ERROR`             | Falló el procesamiento de la página; se reintenta al reprocesar el mismo PDF. |

**Envío**

| Estado       | Significado                                                                                                                                                              |
| ------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `PENDIENTE`  | Listo para enviarse (o aplazado por el tope).                                                                                                                            |
| `ENVIANDO`   | En curso.                                                                                                                                                                |
| `ENVIADO`    | ACS **aceptó** el correo. No garantiza que llegó al buzón.                                                                                                               |
| `FALLIDO`    | Error definitivo (por ejemplo, adjunto demasiado grande o rechazo de ACS). Se puede reintentar.                                                                          |
| `SIN_CORREO` | Correo vacío o con formato inválido. Corrige el Excel y reencola.                                                                                                        |
| `INCIERTO`   | Hubo un corte y **no se sabe** si ACS lo aceptó (o la app se interrumpió a mitad de envío). No se reintenta solo, para no duplicar: verifica en ACS antes de reintentar. |

**Entrega** (requiere el [Paso 1b](#paso-1b-seguimiento-de-entrega-azure-monitor))

| Estado final              | Significado                                                                                 |
| ------------------------- | ------------------------------------------------------------------------------------------- |
| `Entregado`               | El servidor del destinatario aceptó el correo (no garantiza bandeja de entrada ni lectura). |
| `Rebotado`                | El correo rebotó (buzón inexistente, etc.). Corrige la dirección en _Actualizar correos_.   |
| `Suprimido`               | ACS no lo envió porque la dirección está en su lista de supresión.                          |
| `Spam/Cuarentena`         | Filtrado como spam o puesto en cuarentena.                                                  |
| `Enviado (sin confirmar)` | ACS lo aceptó pero aún no hay informe de entrega (puede tardar minutos).                    |

---

## Pruebas

```bash
python -m pytest src/tests -q
```

Todas deben pasar. No requieren Azure, Tesseract ni internet: usan un cliente de correo simulado.

Prueba manual recomendada antes de la campaña (envía solo a tu propio correo):

1. Prepara un Excel con 1–3 personas cuyo correo sea **tuyo** (el de prueba que te asignaron), y un PDF con sus cartas.
2. Carga el Excel, procesa el PDF y revisa el Monitoreo.
3. En _Envío Masivo_, revisa la vista previa y pulsa **Iniciar envío masivo**.
4. Revisa tu bandeja en Outlook de escritorio y en el celular: PDF correcto, logo del pie visible, campos reemplazados y que no caiga en spam.
5. Usa **Reiniciar Campaña** para limpiar antes de cargar los datos reales.

---

## Seguridad y datos personales

- **Secretos:** la cadena de conexión de ACS vive solo en el `.env` (con `chmod 600`) o en variables de entorno del sistema. Nunca en el código ni en git. Si se filtra, regenera la clave en el portal de Azure.
- **Acceso:** sin login propio. Protege el acceso a la VM y a la app (túnel SSH, Bastion, VPN o NSG).
- **Datos personales:** `DIR_DATOS` contiene nombres, correos y cartas. Restringe el acceso a esa carpeta, haz respaldos de la VM y define cuánto tiempo conservas los datos. _Reiniciar Campaña_ elimina los PDFs divididos y, si dejas marcada la casilla de copia, conserva un respaldo de la base de datos (`proyecto_respaldo_*.db`) en `DIR_DATOS`: desmárcala si tu entidad no lo necesita, o bórralo cuando ya no haga falta. El reporte final (`reportes/reporte_control_FINAL_*.xlsx`) también contiene datos personales.
- **Una sola instancia:** el control de envíos vive en la memoria del proceso. No ejecutes dos copias de la app sobre los mismos datos.
- **Reinicios:** si el proceso se interrumpe durante un envío, lo que estaba en vuelo queda `INCIERTO`; el resto sigue `PENDIENTE` y se retoma al pulsar de nuevo el botón.

---

## Solución de problemas

| Síntoma                                                  | Qué revisar                                                                                                                                                                                                                                         |
| -------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| «No se encontró Tesseract / Poppler»                     | Instálalos y comprueba el `PATH`, o define `RUTA_TESSERACT` / `RUTA_POPPLER` en el `.env`. Usa el botón _Verificar Dependencias_.                                                                                                                   |
| «Le falta el idioma español (spa)»                       | Instala `tesseract-ocr-spa` (Linux) o marca _Spanish_ al instalar Tesseract (Windows).                                                                                                                                                              |
| «Enviado (sin confirmar)» para siempre                   | Falta `LOG_ANALYTICS_WORKSPACE_ID`, el diagnóstico _Email Status Update_ o el rol _Log Analytics Reader_ de la identidad (ver [Paso 1b](#paso-1b-seguimiento-de-entrega-azure-monitor)). El motivo aparece en la pestaña _Rebotes y Reporte final_. |
| Todos quedan `SIN_CORREO`                                | El Excel no tiene la columna de correo con un encabezado aceptado (`Correo` o `Correo electrónico`).                                                                                                                                                |
| La pestaña del Excel no se carga                         | Falta la columna `Nombre`/`Nombre completo` o `ID`, o hay IDs repetidos.                                                                                                                                                                            |
| «No se encontró el pie de página corporativo»            | Verifica `pie_pagina.html` y `pie_pagina.txt` (o `RUTA_PIE_HTML` / `RUTA_PIE_TXT`).                                                                                                                                                                 |
| «El pie usa el logo pero no se encontró…»                | Verifica `RUTA_LOGO`, o quita `cid:logo_pgn` del `pie_pagina.html`.                                                                                                                                                                                 |
| Errores de ACS con código 429                            | Se superó la cuota. Baja `MAX_POR_MINUTO` y `TOPE_ENVIOS`. Los 429 se reintentan solos con espera.                                                                                                                                                  |
| `database is locked`                                     | La base debe estar en disco local. Si `DIR_DATOS` es una unidad de red, usa `SQLITE_JOURNAL_MODE=DELETE`.                                                                                                                                           |
| Aviso «Import "envios" could not be resolved» en VS Code | Es solo del editor: usa el `pyrightconfig.json` / `.vscode/settings.json` del proyecto y selecciona el intérprete del `.venv`.                                                                                                                      |
| Cambié el `.env` y no pasa nada                          | Reinicia Streamlit: el `.env` se lee al arrancar.                                                                                                                                                                                                   |
