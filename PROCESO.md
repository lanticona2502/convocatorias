# Consolidado de convocatorias: cómo funciona

Este proceso revisa el sitio convocatoriasdetrabajo.com, reúne las convocatorias nuevas, descarga sus bases y genera archivos Excel con la información ordenada y filtrada.

## Qué hace, paso a paso

1. **Busca convocatorias.** Revisa el mapa del sitio y las páginas de listados por categoría. También retoma las convocatorias que quedaron pendientes en una ejecución anterior.
2. **Lee cada convocatoria.** Guarda cargo, institución, fechas, modalidad, departamento y requisitos.
3. **Descarga las bases.** Son los documentos PDF o Word de cada convocatoria, de los que se extrae el texto para clasificar la oferta.
4. **Clasifica.** Asigna un área, un perfil y un nivel de relación con las áreas de interés, según las palabras clave configuradas.
5. **Guarda y exporta.** Registra todo en una base de datos para no repetir trabajo y genera los archivos Excel.

## Cómo se ejecuta

Desde la carpeta del proyecto, en PowerShell o en el símbolo del sistema:

| `python convocatorias.py` | Ejecución completa: busca ofertas nuevas, descarga bases y genera los Excel. |
| `python convocatorias.py --sin-documentos` | Igual, pero sin descargar las bases. Es más rápido. |
| `python convocatorias.py --reclasificar` | Solo vuelve a generar los Excel con los datos ya guardados. No consulta el sitio. |

Cada ejecución crea un archivo de registro en la carpeta `log`, con la hora de cada paso.

Ejecución en segundo plano:
Start-Process -FilePath python -ArgumentList "convocatorias.py" -WorkingDirectory "C:\Personal\Proyectos\Convocatorias" -WindowStyle Hidden

## Monitorear proceso.
cd C:\Personal\Proyectos\Convocatorias
powershell -ExecutionPolicy Bypass -File .\estimar_tiempo.ps1

## Cuidado con el sitio

- **Pausa entre consultas:** espera 1 segundo después de cada página consultada. Así no se hacen peticiones seguidas y rápidas.
- **Respeta robots.txt:** antes de consultar una página, el proceso revisa las reglas que el sitio publica. Si una página está bloqueada, la omite y deja constancia en el registro.
- **Identificación:** se presenta al sitio con el nombre "ConvocatoriasConsolidado", por si el administrador necesita contactar.
- **Sin repetir:** las convocatorias ya guardadas no se vuelven a descargar, salvo que sigan vigentes o hayan quedado pendientes.
- **Límite:** no hay un tope de páginas por ejecución. Conviene correrlo en horas de poca carga.

## Archivos que genera

Todos quedan en la carpeta `data`:

- **`convocatorias.xlsx`**: archivo completo. Tiene estas hojas:
  - Principal: todas las convocatorias, con su estado (vigente o no).
  - Pendientes: convocatorias que no se pudieron leer o cuyas bases faltan.
  - Exclusiones: convocatorias descartadas por las reglas de exclusión.
  - Documentos: bases descargadas y su texto.
  - Log: resumen de la última ejecución.
- **`convocatorias_seleccion.xlsx`**: solo las convocatorias que cumplen los filtros de selección.
- **`convocatorias.db`**: base de datos interna. No se abre directamente; sirve para no repetir trabajo.

**Importante:** cada ejecución **sobrescribe** los dos Excel. Si necesitas conservar una versión, cópiala antes.

La carpeta `log` guarda un archivo por ejecución y no se sobrescribe.

## Configuración (`config.json`)

Estos son los ajustes que puedes cambiar. Cambiar un valor no requiere modificar el programa; el cambio aplica en la siguiente ejecución.

### Conexión con el sitio

| Ajuste | Para qué sirve |
|---|---|
| `base_url` | Dirección del sitio que se revisa. |
| `user_agent` | Nombre con el que el proceso se presenta al sitio. |
| `timeout_seconds` | Tiempo máximo de espera por página antes de considerarla fallida. |
| `request_delay_seconds` | Pausa entre consultas. Valor actual: 1 segundo. Subirlo es más cuidadoso con el sitio, pero hace la ejecución más lenta. |
| `max_pages_per_listing` | Cuántas páginas revisa como máximo en cada listado (valor actual: 100). |
| `sitemap` | Ubicación del mapa del sitio, de donde toma la mayoría de las convocatorias. |
| `seed_pages` | Páginas de inicio desde donde el proceso busca listados. |
| `category_prefixes` | Prefijos de los enlaces de categoría que sí se siguen. |
| `download_documents` | Si se descargan las bases. `true` las descarga; `false` no. |

### Archivos de salida

| Ajuste | Para qué sirve |
|---|---|
| `output_dir` | Carpeta donde se guardan los resultados (`data`). |
| `db_file` | Nombre de la base de datos interna. |
| `excel_file` | Nombre del Excel completo. |
| `exclusiones_file` | Archivo con las reglas de exclusión (`exclusiones.json`). |

### Qué convocatorias interesan

| Ajuste | Para qué sirve |
|---|---|
| `terminos_interes` | Palabras que indican que una convocatoria es de interés (por ejemplo, "sistemas", "redes"). |
| `especialidades` | Especialidades que se buscan en los requisitos. |
| `formacion_afin` | Formaciones consideradas afines al perfil. |
| `perfil_terminos` | Palabras que describen el perfil profesional buscado. |
| `conocimientos_terminos` | Conocimientos técnicos que se buscan en los requisitos. |
| `perfiles` | Lista de cargos que se reconocen, con las palabras que los identifican. |
| `instituciones_alias` | Nombres alternativos de instituciones, para unificarlos (por ejemplo, "reniec" → "RENIEC"). |
| `departamentos` | Lista de departamentos del país, para ubicar cada convocatoria. |

### Selección final (`seleccion`)

Define qué convocatorias entran en `convocatorias_seleccion.xlsx`:

| Ajuste | Para qué sirve |
|---|---|
| `dias_antiguedad` | Solo incluye convocatorias publicadas en los últimos N días (valor actual: 7). |
| `estado` | Estado requerido, normalmente "Vigente". |
| `excluir_tipo_contrato` | Tipos de contrato que se descartan (valor actual: "practicante"). |
| `sectores_excluidos` | Sectores que se descartan (por ejemplo, "Público"). |
| `excluir_colegiatura` | Si se descartan las convocatorias que exigen colegiatura ("Sí" o "No"). |

## Puntos a revisar

- Las reglas de exclusión están en `exclusiones.json`. Cambiarlas no requiere tocar el programa, pero sí una nueva ejecución con `--reclasificar` para aplicarlas a lo ya guardado.
- Las convocatorias de la hoja Pendientes deben revisarse manualmente. El proceso las reintenta en la siguiente ejecución.
- La clasificación se basa en palabras clave. Puede haber falsos positivos o negativos, así que la revisión manual es parte del flujo.


