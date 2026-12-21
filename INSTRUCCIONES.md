# Conversión de certificados a archivo plano — Guía de instalación

**LaCardio · Recolección Radicación**
Solución por **Tarea Programada de Windows** (sin licencia Power Automate Premium).

Esta guía deja funcionando la conversión automática de los certificados de
radicación (PDF, XLSX, XLS, CSV) al archivo plano `|factura|radicado|fecha`
(cada línea inicia con pipe, p. ej. `|11369708|A005522587|2026/07/09`).

---

## 1. Cómo encaja en el proceso completo

```
Correo llega
  → [Flujo Cloud, ya funciona] filtra adjuntos, los guarda en
    OneDrive\Radicacion\Entrantes y mueve el correo a "Pendiente"
  → [OneDrive] los archivos bajan solos a tu carpeta local
  → [Tarea Programada, cada 10 min] ejecuta convertir_certificados.bat
      → lee los archivos locales
      → extrae |factura|radicado|fecha de cada uno
      → los agrega al plano (sin duplicar)
      → mueve los procesados a "Procesados"
      → escribe el log de trazabilidad
  → [Tu flujo de cargue existente] toma el plano
```

No requiere Power Automate Premium: el flujo cloud (gratuito) recolecta, y
Windows + Python (gratuito) convierten.

---

## 2. Estructura de carpetas recomendada

**Código — carpeta LOCAL (no sincronizada):**

```
C:\Radicacion\
    convertir_certificados.py     (el script)
    convertir_certificados.bat    (el lanzador)
    requirements.txt              (dependencias)
    corridas\                     (se crea sola: log de cada ejecución)
```

**Datos — carpeta de OneDrive (SINCRONIZADA):**

```
...\OneDrive - Fundacion Cardioinfantil\Radicacion\
    Entrantes\                    (donde el flujo cloud deja los archivos)
    Procesados\                   (archivos ya convertidos, CLASIFICADOS:)
        <Entidad>\<Año>\<Mes>\        p.ej.  Nueva EPS\2026\07\
    radicacion_plano.txt          (el archivo plano ÚNICO y acumulativo)
    log_conversion.csv            (trazabilidad por archivo)
```

Los archivos procesados se archivan automáticamente por **entidad**, luego
**año**, luego **mes** de la fecha de radicación. Si un archivo trae varias
facturas de meses distintos, se archiva por el mes del **primer registro**
(pero cada factura conserva su fecha real en el plano). El **plano y el log
siguen siendo únicos** — no se separan por entidad.

---

## 3. Instalación (una sola vez)

### 3.1 Copiar los archivos
Copia `convertir_certificados.py`, `convertir_certificados.bat` y
`requirements.txt` a `C:\Radicacion\`.

### 3.2 Instalar las librerías de Python
Abre **CMD**, ve a la carpeta y ejecuta:

```
cd C:\Radicacion
python -m pip install -r requirements.txt
```

Si no tienes permisos de administrador, usa:
`python -m pip install --user -r requirements.txt`

### 3.3 Averiguar la ruta REAL de tu carpeta de OneDrive
1. Abre el **Explorador de archivos**.
2. En el panel izquierdo entra a tu **OneDrive** y navega hasta la carpeta
   `Radicacion\Entrantes` (la misma donde el flujo cloud guarda los adjuntos).
3. Haz clic en la **barra de direcciones** y **copia la ruta completa**.
   Se verá parecido a:
   `C:\Users\nestor\OneDrive - Fundacion Cardioinfantil\Radicacion\Entrantes`

### 3.4 Editar el .bat
Abre `convertir_certificados.bat` con el Bloc de notas y, en la sección
**CONFIGURACION**, reemplaza las rutas de ejemplo por las tuyas reales
(pega la ruta del paso 3.3 y ajusta las de `Procesados`, plano y log).
Guarda.

### 3.5 Marcar la carpeta como "Conservar siempre en este dispositivo"
Importante por OneDrive "Archivos a petición": haz clic derecho sobre la
carpeta **`Radicacion`** en OneDrive → **"Conservar siempre en este
dispositivo"**. Así los archivos están físicamente en disco cuando el script
los lee (si no, podrían ser solo accesos en la nube y el script no los vería).

---

## 4. Prueba manual (antes de programar)

1. Envía un correo de prueba con un certificado adjunto al buzón de radicación.
2. Espera a que el flujo cloud lo procese y a que OneDrive **baje** el archivo
   a tu carpeta local `Entrantes` (verifica que el archivo aparezca en el disco).
3. Haz **doble clic** en `convertir_certificados.bat`.
4. Debe abrirse una ventana negra que muestra un JSON de resultado, por ejemplo:
   `{"estado": "OK", "registros_nuevos": 1, ...}`
5. Revisa que:
   - El archivo se movió de `Entrantes` a `Procesados`.
   - En `radicacion_plano.txt` aparece la línea nueva `|factura|radicado|fecha`.
   - En `log_conversion.csv` quedó registrada la conversión.

**Códigos de salida:** `0` = agregó registros nuevos · `1` = corrió bien pero
no había nada nuevo · `2` = error (carpeta inexistente o plano bloqueado).

---

## 5. Programar la Tarea (para que corra sola)

1. Abre el **Programador de tareas** (busca "Task Scheduler" o `taskschd.msc`).
2. Menú derecho → **Crear tarea…** (Create Task, NO "tarea básica").

**Pestaña General**
- Nombre: `Convertir certificados radicacion`
- Marca **"Ejecutar solo cuando el usuario haya iniciado sesión"**
  (así OneDrive está activo y los archivos sincronizados presentes).
- **NO** marques "Ejecutar con privilegios más altos" (un proceso elevado
  puede no ver las rutas de OneDrive del usuario).

**Pestaña Desencadenadores (Triggers)** → Nuevo…
- Iniciar la tarea: **Según una programación** → **Diariamente**.
- Marca **"Repetir cada: 10 minutos"** durante **"Indefinidamente"**.
- (Opcional) Limita a tu horario laboral si no quieres que corra de noche.

**Pestaña Acciones (Actions)** → Nueva…
- Acción: **Iniciar un programa**.
- Programa o script: la ruta del .bat →
  `C:\Radicacion\convertir_certificados.bat`
- (No necesita argumentos: el .bat ya trae todo.)

**Pestaña Condiciones (Conditions)**
- Si es un portátil, **desmarca** "Iniciar la tarea solo si el equipo está
  conectado a la corriente".

**Pestaña Configuración (Settings)**
- Marca **"Si la tarea ya se está ejecutando, no iniciar una nueva instancia"**
  (evita que dos corridas se pisen).
- (Opcional) "Detener la tarea si se ejecuta más de: 1 hora".

3. **Aceptar**. Listo: cada 10 minutos revisará `Entrantes` y convertirá lo
   que llegue.

---

## 6. Mantenimiento y avisos

- **Archivos NO reconocidos (carpeta OTROS):** los que no coinciden con ningún
  convenio se mueven a `Procesados\OTROS\<año>\<mes>` (por año/mes de llegada) y
  aparecen en el log como `NO_RECONOCIDO`. Revísalos de vez en cuando: puede ser
  un convenio nuevo o un archivo que no correspondía. Los archivos que dan
  `ERROR` (p. ej. aún sincronizándose por OneDrive) se quedan en `Entrantes`
  para reintentarse en la siguiente corrida.
- **No abras el plano en Excel/Bloc de notas mientras corre** el proceso: si
  el archivo está bloqueado, el script devuelve error (código 2). Ábrelo solo
  para consultarlo y ciérralo.
- **Para depurar:** cada corrida guarda su salida en `C:\Radicacion\corridas\`
  y se acumula en `historico.txt`. Ahí ves qué pasó en cada ejecución.
- **Convenios soportados:** Nueva EPS, Allianz, AZV-Activa, Mutual Ser,
  Sanitas, SURA, Coosalud, UPTC (PDF); Famisanar, Capital Salud, Ecopetrol,
  Coomeva (XLSX); Compensar (XLS); Colmédica, Aliansalud (CSV). La detección
  es por contenido, no por nombre de archivo. Lo que no corresponda a ningún
  convenio va a la carpeta **OTROS**.

---

## 7. Cortes de cargue a Servinte (5:00 am y 5:00 pm)

El plano consolidado es acumulativo y NO debe cargarse completo a Servinte
(recargaría lo ya cargado). El cargue se hace por **cortes**: archivos delta
con solo las líneas nuevas desde el corte anterior.

**Estructura que se agrega dentro de `plano\`:**

```
plano\
    radicacion_plano.txt          (consolidado — NO se carga a Servinte)
    rln_envios.xlsx               (relaciones de envío — exportar de Servinte)
    backups\                      (fotos diarias del consolidado)
    cortes\
        corte_2026-07-09_0500.txt     ← ESTO es lo que carga Servinte
        corte_2026-07-09_1700.txt
        control_cortes.txt            (claves ya incluidas en algún corte)
        ultimo_corte.txt              (ruta completa del último corte)
        pendientes_relacion.txt       (facturas sin relación de envío aún)
        cargados\                     (mueve aquí cada corte tras cargarlo)
```

**Instalación:** copia `generar_corte.py` y `generar_corte.bat` a
`C:\Radicacion\` (usa `openpyxl`, ya incluida en `requirements.txt`).

**Programación:** en el Programador de tareas crea UNA tarea nueva
("Generar corte radicacion") igual a la de conversión (misma pestaña
General y Configuración) pero con DOS desencadenadores diarios:
uno a las **5:00 a.m.** y otro a las **5:00 p.m.**, SIN repetición.
Acción: `C:\Radicacion\generar_corte.bat`.

**Consumo desde tu flujo desktop de Servinte:**
1. Leer `cortes\ultimo_corte.txt` → contiene la ruta del corte a cargar.
2. Cargar ese archivo en Servinte.
3. Al terminar OK, **mover** el corte a `cortes\cargados\` (acción
   "Move file(s)"). Así los archivos que queden sueltos en `cortes\` son
   los pendientes de cargar — si un cargue falla, el corte sigue ahí.

**Fecha de la relación de envío:** ninguna factura sale en el corte con una
fecha anterior a la de su relación de envío (Servinte la deja en `EV`).
Antes de cada corte, exporta de Servinte la relación de envíos y guárdala
como `plano\rln_envios.xlsx`, reemplazando la anterior. Debe traer las columnas
`n_factura` y `fec_envio`. Para cada factura:
- Fecha del plano igual o posterior a la de envío → sale sin cambios.
- Fecha del plano anterior a la de envío → sale con la fecha de envío.
- Factura que no está en el Excel → no sale; queda en
  `cortes\pendientes_relacion.txt` y saldrá sola cuando el Excel la incluya.
- Factura en varias relaciones → se usa la fecha de envío más reciente.

Si `rln_envios.xlsx` no existe o está dañado, no se genera corte (código 2).
El consolidado `radicacion_plano.txt` conserva la fecha del certificado.

**Reglas de seguridad del corte:**
- Un registro solo sale en UN corte (control por clave factura|radicado).
- Si no hay novedad, no se genera archivo ni se toca `ultimo_corte.txt`.
- Si la conversión estaba escribiendo el plano en el mismo instante del
  corte, la línea a medias se ignora y sale completa en el corte siguiente.
- NUNCA edites a mano `control_cortes.txt`: si necesitas recargar un
  registro en Servinte, es mejor manejarlo directamente allá.
