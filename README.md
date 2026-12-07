# Aplicativo SyE MIMP

**Sistema de Seguimiento y Evaluación de Políticas Nacionales del MIMP**
Oficina General de Monitoreo, Evaluación de Políticas y Gestión Descentralizada | Oficina de Monitoreo y Evaluación de Políticas

Aplicativo web para que las entidades responsables registren cada año la información de los indicadores de las políticas nacionales multisectoriales a cargo del Ministerio de la Mujer y Poblaciones Vulnerables (MIMP). La OMEP revisa cada registro y lo aprueba u observa.

- **Autor:** Luis Ángel Rodas Palomino
- **Licencia:** todos los derechos reservados (ver [LICENSE](LICENSE)). El repositorio es público para su consulta; su contenido no puede usarse, copiarse ni distribuirse sin autorización escrita del autor.

## Contenido

| Carpeta | Versión | Uso |
|---|---|---|
| [`src/`](src) | Versión 14 (recojo 2027, información al cierre de 2026) | Proyecto de Apps Script vinculado al Excel del recojo |
| [`version-anterior-recojo-2026/`](version-anterior-recojo-2026) | Versión inicial (recojo 2026, información 2025) | Proyecto independiente; se conserva como referencia del diagnóstico |

### Versión 14 (`src/`)

| Archivo | Contenido |
|---|---|
| `Code.js` | Servidor: acceso al Excel, usuarios y sesiones, registros, envío, aprobación y observación |
| `Periodo.js` | Menú «Aplicativo SyE» del Excel: verificar configuración, preparar nuevo periodo y cargar datos precargados |
| `Index.html` | Página base y bibliotecas |
| `CSS.html` | Estilos, nota institucional y marcas de agua |
| `JavaScript.html` | Interfaz (React con JSX compilado en el navegador) |
| `appsscript.json` | Manifiesto: zona horaria, permisos y configuración de la aplicación web |

## Tecnología

Google Apps Script (V8) vinculado a una hoja de cálculo de Google, con `HtmlService`; interfaz en React 18, Bootstrap 5, DataTables y Chart.js. El mismo código sirve para cualquier año: el periodo se configura en la hoja «Config» y los textos usan el marcador `{AÑO}`.

## Despliegue

1. Copiar el Excel del recojo; el proyecto de Apps Script viaja con la copia.
2. Desde el Excel, menú «Aplicativo SyE» → «Verificar y actualizar configuración» y, para un año nuevo, «Preparar nuevo periodo…».
3. En el editor de Apps Script: «Implementar» → «Nueva implementación» → «Aplicación web» (ejecutar como el propietario; acceso: cualquier usuario).
4. Para actualizar el código con [clasp](https://github.com/google/clasp): `clasp push`, `clasp create-version "<descripción>"` y `clasp update-deployment <id> -V <versión>`. El archivo `.clasp.json` no se versiona.

## Historial

| Versión | Fecha | Cambio principal |
|---|---|---|
| Inicial | mayo de 2026 | Formulario web del recojo 2026 (información 2025) |
| 13 | 5 de diciembre de 2026 | Adecuación para el recojo 2027: aplicativo vinculado al Excel, año configurable, revisión obligatoria, fichas técnicas 2026 y retiro de la PNIG |
| 14 | 5 de diciembre de 2026 | Nota institucional al pie y marcas de agua «Sistema de Seguimiento y Evaluación MIMP» |
