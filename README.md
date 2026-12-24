# Control de Actividades · UCC Campus León
## Versión 2 — planificación, seguimiento y evidencias

Aplicación web para Google Apps Script + Sheets + Drive. La unidad de control es una **ocurrencia de actividad**: el POA alimenta el plan mensual; una actividad mensual puede asignarse a varias semanas; cada ejecución semanal queda identificada por su propio ID. Los indicadores y metas no se inventan ni se recalculan automáticamente.

```mermaid
flowchart LR
  P[POA aprobado] --> M[Plan mensual]
  M --> S[Agenda semanal]
  P --> A[Actividad adicional]
  A --> S
  S --> E[Registro de ejecución]
  E --> F[Informe Docs + PDF]
  E --> R[Registro consolidado en Sheets]
  D[Listas y fotografías] --> F
```

### Qué incluye

- Panel general, catálogo POA, plan mensual, agenda semanal, ejecución/evidencias y seguimiento. Interfaz adaptativa para computadora y móvil, en español.
- Calendario operativo 2027 de lunes a domingo con semanas 1–4 o 1–5 por mes, incluidas las semanas que atraviesan límites de mes (abril inicia el 29/03, septiembre el 30/08, diciembre el 29/11). Para otros años, regla de la semana que contiene el jueves; revisar el calendario institucional antes de utilizar esos años.
- Importación por coordinación del Excel aprobado (copiar/pegar A:J, cabeceras y filas completas; acepta indicadores combinados y varias actividades). Vista previa, validación, importación idempotente por actividad. No se cargan metas o POA reales en el repositorio público.
- Área responsable, persona responsable, áreas de apoyo, indicador, meta y área de conocimiento. Tipos de actividad, protagonistas multiselección, eje ENE, fecha, horas, descripción, objetivo, lugar y resultados. Catálogos editables desde Sheets.
- Plan mensual con múltiples semanas y fecha tentativa; agenda filtrada por mes, semana y área. Actividades adicionales con indicador y motivo obligatorio, sin generar una fila ficticia en el plan mensual.
- El área responsable registra resultados, M/V/T por categoría y finaliza; las áreas de apoyo consultan y aportan archivos al mismo expediente. Una actividad no se contabiliza varias veces por sus áreas de apoyo. Estado explícito: **Agendada → Ejecutada → Finalizada**; cancelación registrada sin borrar el historial. Se puede actualizar el borrador de ejecución antes del cierre.
- Evidencias: JPEG/PNG, listas PDF/DOCX/XLSX y otros archivos compatibles, máximo 4 MB por archivo y 50 por actividad. El informe presenta datos, resultados, participaciones y enlaces de evidencia; incluye las fotos cuando pueden insertarse. Archivo Google Docs y PDF.
- Control_Registros es el registro consolidado; exportación CSV compatible con Excel. La tabla de seguimiento cuenta actividades únicas, no personas únicas entre distintos eventos ni porcentajes automáticos de cumplimiento de indicadores.
- Registro de auditoría, validaciones de servidor, bloqueo de concurrencia en escrituras y autorización por correo institucional.

## Instalación piloto

1. Haz una copia privada de la hoja que se usaba como base (o crea una nueva hoja en la cuenta institucional). Abrir **Extensiones → Apps Script**.
2. Copiar estos archivos del repositorio: `Core.gs`, `Code.gs`, `Index.html`, `Styles.html`, `Client.html`, `appsscript.json`. No copiar los archivos de pruebas ni `demo.cjs` al proyecto de Apps Script.
3. En Propiedades del script agrega `CONTROL_ADMIN_EMAIL` con un correo institucional real. Ejecuta **setupControl_** manualmente desde el editor vinculado, y concede permisos. Crea las hojas nuevas, configura el ID de la hoja y registra ese administrador. Las hojas anteriores no se sobrescriben. Si existe `Coordinadores`, copia solo las cuentas activas no duplicadas. Revisa la pestaña Control_Usuarios y unifica nombres de coordinación antes de usarla.
4. En `Control_Usuarios` configura `correo | nombre | coordinacion | rol | activo`; roles `admin` o `coordinador`; activo `true`. Mantén la hoja de datos restringida a administradores y al propietario del script. Los coordinadores usan la aplicación, no la hoja maestra. No entregues permiso de editor del script a usuarios operativos.
5. Publicar como Web App, ejecutar como propietario/deployer, y acceso **solo al dominio institucional**. La aplicación debe utilizar una cuenta de Google Workspace del mismo dominio. Verificar con dos cuentas reales que Session.getActiveUser().getEmail() retorna la identidad: si Google devuelve vacío se deniega el acceso, no se suplanta la identidad. No cambiar a acceso anónimo. Consulta https://developers.google.com/apps-script/reference/base/session y https://developers.google.com/apps-script/guides/web.
6. En Catálogo POA, como admin, selecciona el área de pertenencia y pega las columnas A:J del Excel institucional adaptado (también sirve su versión con una fila por actividad y celdas combinadas). Repite por cada coordinación, incluidos los POA TIC y Bienestar. El catálogo acepta códigos internos diferenciados de los institucionales. Revisa indicadores, metas y trimestres en la vista previa. Columnas opcionales `codigoEN` y `codigoENAplicado` se completan en Control_POA cuando estén confirmadas; no se asignan códigos EN de 2024–2026 a indicadores 2027 por coincidencia del número.
7. Revisa Control_Listas; los ejes de referencia, áreas de conocimiento, tipos y nombres de coordinación son editables. Los listados de usuarios responsables se generan a partir de las cuentas activas, no de correos suministrados por el navegador.
8. Cuando se definan las carpetas, establece `CONTROL_EVIDENCE_ROOT_ID` con una carpeta privada de Drive a la que tenga acceso el publicador. No necesitas configurarla para planificar o registrar ejecución. El permiso de lectura se añade a usuarios activos de las áreas involucradas y administradores; las cuentas no participantes no se añaden. Revisa permisos heredados, restricciones del dominio y almacenamiento de datos antes de subir listas reales.

### Estructura de evidencias

```text
Raíz privada
└── EVIDENCIAS 2027
    └── Área responsable
        └── 04 Abril
            └── Semana 1
                └── A-<id> Nombre de actividad
                    ├── Fotos/
                    ├── Listas/
                    ├── Otras evidencias/
                    ├── Informe A-<id> (Google Docs)
                    └── Informe A-<id>.pdf
```

Los accesos de apoyo apuntan a esta misma carpeta y actividad, nunca a copias por cada coordinación. No se ejecuta ningún cambio en las carpetas reales hasta configurar y utilizar la app.

## Hojas nuevas (no destructivas)

| Hoja | Propósito |
|---|---|
| Control_Usuarios | Coordinaciones, responsables activos y roles |
| Control_Listas | Catálogos institucionales |
| Control_POA | Acciones anuales, indicadores, meta, trimestres y datos EN |
| Control_Mensual | Programaciones y semanas seleccionadas |
| Control_Agenda | Ocurrencias semanales y origen planificado/adicional |
| Control_Registros | Ejecución, cantidades M/V/T, datos de actividad, enlaces de informe |
| Control_Evidencias | Archivos subidos, identidad y fecha |
| Control_Historial | Auditoría de modificaciones |

### Demostración local — sin Google Workspace

Con Node.js 18+ ejecutar `node demo.cjs` y abrir http://127.0.0.1:8787/ (o `?perfil=admin` para probar la importación). La demo usa exclusivamente datos ficticios en memoria, no crea archivos reales ni autentica cuentas ni contacta Drive. Al detener el servidor se pierden los cambios. Para el informe/evidencia simulado los enlaces no corresponden a archivos reales.

### Pruebas

`node --test tests/control.test.cjs` prueba el calendario, importación, roles, vínculo mensual-semanal, actividad adicional, formatos, participantes, cancelaciones, carpeta compartida y cierre idempotente con adaptadores simulados de Sheets y Drive.
Prueba opcional de navegador: instalar Playwright y Chromium localmente (`npm install --no-save playwright`, `npx playwright install chromium`); ejecutar `node tests/browser.cjs` (también se puede configurar CHROMIUM_PATH). La prueba GUI recorre el flujo, y toma capturas de escritorio y móvil. Confirmar el flujo con datos ficticios en un despliegue piloto antes de introducir información de estudiantes.

## Próxima etapa institucional (pendiente de configuración)

- Vincular las carpetas y el archivo estadístico oficial de cada coordinación, una vez conocidos sus IDs, cabeceras y regla de acceso. Exportar una fila por ocurrencia; usar el ID de agenda como clave para actualizar, no añadir duplicados.
- Ajustar el formato del informe a la plantilla de Gestión de Calidad y eventuales listas de asistencia nominales, preservando datos personales dentro de Drive privado.
- Validar fichas metodológicas de indicadores (participaciones vs. personas únicas, proyectos, porcentajes, etc.), reportes por trimestre, evidencia exigible y reglas de revisión/aprobación.
- Historial de rectificaciones con versionado después del cierre y reprogramación avanzada. En esta versión, las actividades aún no ejecutadas se corrigen cancelando y creando una nueva; el historial permanece.
- Probar políticas de Workspace, permisos heredados y cuotas de Apps Script antes de activar para todas las áreas.
