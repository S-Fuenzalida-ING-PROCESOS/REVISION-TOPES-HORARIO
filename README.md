# REVISION-TOPES-HORARIO

Horario interactivo de Ingeniería UANDES para revisar topes entre NRC.
Piloto para el periodo **202710**.

- Una sola vista, sin login: cualquiera con el enlace puede entrar.
- Filtros por área, materia, curso, sección, título, NRC, LC, sala, tipo y profesor.
- **Cargar ramos inscritos por RUT de alumno**: filtra automáticamente los NRC
  del alumno (reporte UG307) y revisa sus topes.
- Revisión de topes de la selección actual, con lista de topes y celdas marcadas.
- Descarga del Excel de la hoja HORARIO.

## Estructura

```
index.html, app.js, styles.css   Sitio estático (GitHub Pages)
data/config.json                 Periodo y URL del Web App (lo escribe Apps Script)
data/data.json                   Filas de la hoja HORARIO (lo escribe Apps Script)
apps-script/Web.gs               Parámetros, UG307, Web App, publicación, descarga
apps-script/Horario.gs           Lógica de construcción del horario (ver paso 2)
```

> El `data/data.json` incluido es una **muestra con datos 202620** para probar
> el sitio. Se reemplaza en la primera publicación desde Apps Script.

## Puesta en marcha

### 1. Repositorio y GitHub Pages
1. Crear el repositorio `REVISION-TOPES-HORARIO` y subir estos archivos.
2. Settings → Pages → Deploy from branch → `main` / root.
3. Crear un token **fine-grained** con permiso *Contents: Read and write*
   solo sobre este repositorio.

### 2. Google Sheet y Apps Script
1. Crear el Google Sheet del periodo 202710 (hojas `NRC POR PERIODO`, etc.).
2. Extensiones → Apps Script. Crear dos archivos:
   - `Web.gs`: pegar `apps-script/Web.gs` completo.
   - `Horario.gs`: pegar del script anterior el bloque que va **desde
     `function normalizeName(str) {` hasta el final de `updateSalasPruebas()`**
     (justo antes del comentario `// REVISAR AJUSTES DPSA`). Ese bloque no cambia.
     No copiar nada de lo que está antes de `normalizeName`: ya está en `Web.gs`.
3. Recargar el Sheet. Aparece el menú **Macros**.
4. Macros → Configurar MAESTRO fuente · Configurar GitHub.
5. Completar `PARAMETROS_HORARIO` (PERIODO, fechas de CLAS y AYUD/LAB).

### 3. Web App
1. Implementar → Nueva implementación → Aplicación web.
   *Ejecutar como:* Yo · *Quién tiene acceso:* Cualquier persona.
2. Macros → Configurar URL Web App (pegar la URL `/exec`).

Al cambiar `Web.gs` hay que crear una **nueva versión** de la misma
implementación (Gestionar implementaciones → editar → Nueva versión) para que la
URL no cambie.

### 4. Inscripciones (UG307)
1. Archivo → Importar → subir el Excel UG307 → *Insertar hojas nuevas*.
2. Renombrar la hoja importada a `UG307`.
3. Macros → Importar inscripciones UG307.
   - Se crea la hoja `INSCRIPCIONES` con solo RUT, NRC, materia, curso y asignatura
     del periodo configurado (sin nombres).
   - Se ofrece eliminar la hoja `UG307` original.

Repetir cada vez que haya un UG307 nuevo (se invalida el caché automáticamente).

### 4b. Caso excepcional: Bases para el Estudio de Ingeniería (ING1400)
El curso dura solo la primera semana y en MAESTRO queda en blanco. Sus bloques van
en la hoja `HORARIO BASES ESTUDIO ING` del Sheet (mismo formato que `NRC POR PERIODO`:
una fila por bloque, hora en la columna del día, `INICIO` y `FIN` con la fecha exacta, `TIPO`).
- Importar el Excel del periodo con *Insertar hojas nuevas* (la hoja ya trae ese nombre),
  o crearla vacía con Macros → Crear hoja HORARIO BASES ESTUDIO ING.
- *Crear Horario* agrega esos bloques a `HORARIO`. Para esos NRC la hoja manda sobre los
  bloques semanales de MAESTRO; AREA, PLAN y TITULO salen de MAESTRO.
- Como el resto de las filas, toman de `NRC POR PERIODO` el nombre Banner del profesor
  (*Crear Horario*) y la SALA (*Llenar Salas Horario*).

### 5. Horario y publicación
Macros → Crear Horario → Llenar Salas Horario → Actualizar Salas Pruebas →
**Publicar/Actualizar web**. Antes, *Diagnosticar* muestra si falta algo.

## Privacidad

- La relación RUT → NRC **no se publica** en GitHub. La web consulta un RUT a la
  vez al Web App, que responde solo NRC, materia, curso y asignatura.
- Límite de consultas por minuto y caché de 10 minutos por RUT.
- El token de GitHub vive solo en Script Properties. No crear hojas con tokens.

## Reglas de topes

Se comparan todos los pares de filas de la selección, salvo: mismo NRC, mismo
curso (otra sección), misma LC o cursos homologables (misma materia y título,
distinto número de curso).

| Tipo | Condición |
|---|---|
| Clase / clase | CLAS, AYUD o LAB del mismo día, con horas que se cruzan **y** periodos INICIO–FIN que se cruzan |
| Evaluación / evaluación | PRBA o EXAM en la misma fecha y con horas que se cruzan |
| Evaluación / clase | PRBA/EXAM que cae sobre una clase de otro curso, solo si la evaluación está fuera del horario regular de su propio curso (si está dentro, el tope ya aparece como Clase / clase) |

Los NRC inscritos que no están en la hoja HORARIO (por ejemplo, CEG u otros
cursos de otras facultades) se listan aparte y no se revisan.

## Fechas de CLAS / AYUD / LAB en HORARIO

Mismas reglas que la hoja DPSA del MAESTRO. Se configuran en `PARAMETROS_HORARIO`:

| Parámetro | Uso |
|---|---|
| `PERIODO` | Si termina en `10` es primer semestre. |
| `CLASS_START` | Inicio de CLAS y de LAB de cursos sin CLAS (tengan o no AYUD). |
| `CLASS_START_PRIMER_SEMESTRE` | Solo primer semestre: reemplaza a `CLASS_START` en cursos con `1` en `Plan Común`. Las AYUD mantienen `AYUD_START`. |
| `AYUD_START` | Inicio de AYUD y de LAB de cursos con CLAS. |
| `CLASS_END` | Fin de CLAS, AYUD y LAB (`AYUD_END` ya no se usa). |
| `FIN_ING1103`, `FIN_ING6103` | Fin propio de Programación y Proyecto de Título 2, en todos sus bloques. |

Cursos con `AREA = FACULTAD CEG`: todos sus bloques terminan el día anterior a su
EXAM (sin EXAM, `CLASS_END`). Prioridad del fin: código con fin propio > CEG > `CLASS_END`.

El ajuste fijo de −2 días al inicio de Plan Común = 1 se eliminó; lo reemplaza
`CLASS_START_PRIMER_SEMESTRE`.
