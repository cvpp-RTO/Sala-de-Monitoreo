# Guía de implementación paso a paso

## A. Excel de Teams (mantener fuera de GitHub)

Libro: `Tablero_Sala_2_Yacimientos_PowerAutomate.xlsx`. Ubicación informada: equipo de Sala de Monitoreo, Documentos compartidos/Tablero.

- Hoja **LA_CALERA**: tabla estructurada `TablaTablero`, columnas `B1:T103` (102 filas de datos bajo el encabezado).
- Hoja **BAJO_DEL_CHOIQUE**: tabla estructurada `TablaBajoDelChoique`, mismas columnas y 102 filas de datos.
- Tabla `STOCK` en La Calera (por ahora no alimenta un tablero de stock).
- Campos de ambas tablas: `Fila`; para cada pozo N de 1 a 6, `SecuenciaPozoN`, `TPNPozoN` y `FechaFracPozoN`.
- Fila de datos 1: nombre y cantidad de etapas de cada pozo. Fila 2: rótulos FECHA / TPN / FRACTURADO. A continuación, etapas `#01` a `#100`.
- No eliminar las dos primeras filas de datos ni alterar los encabezados estructurados.

## B. Crear el repositorio nuevo de GitHub

1. Entrar a GitHub y crear un repositorio **nuevo** propio de la Sala. No modificar el repositorio en producción.
2. Subir `index.html`, `styles.css`, `app.js`, `datos_locales.js`, `data-la-calera.json`, `data-bajo-del-choique.json` y `.nojekyll` a la raíz. **Los JSON iniciales están vacíos deliberadamente**.
3. Crear el archivo de workflow en la ruta literal `.github/workflows/actualizar-datos.yml`; copiar su contenido desde este paquete. Debe existir en la rama predeterminada.
4. En Settings > Actions > General verificar que las políticas permitan ejecución y `GITHUB_TOKEN` con permiso de escribir contenido. El workflow solicita `contents: write`, pero una restricción de organización puede prevalecer.
5. En Settings > Pages seleccionar fuente `Deploy from a branch`, rama principal y carpeta `/(root)`, **solo si se autoriza publicar datos en este entorno**.
6. Una vez publicado, la URL tendrá el formato `https://USUARIO.github.io/REPOSITORIO/`; el nombre real depende del repositorio que crees.

## C. Nuevo flujo en Power Automate (NO editar el original)

1. Clonar el flujo original o crear otro con SharePoint → **Cuando se crea o se modifica un archivo (solo propiedades)**. Seleccionar el sitio y la biblioteca de la Sala.
2. Filtrar por la carpeta `Tablero` y por el **nombre exacto del nuevo Excel**. Si se puede, filtrar mediante una condición en el diseñador para continuar únicamente cuando el Nombre de archivo con extensión coincide. Evita que otros cambios de documentos de la misma biblioteca lancen el flujo.
3. Excel Online (Business): **Enumerar las filas de una tabla**. Seleccionar el libro de Teams y la tabla **`TablaTablero`**. Asignar nombre identificable `Enumerar_La_Calera`.
4. Excel Online (Business): repetir, ahora con **`TablaBajoDelChoique`**; nombre `Enumerar_Bajo_del_Choique`. Son 102 filas cada una, dentro del valor predeterminado de hasta 256 filas del conector. Si amplían el libro, revisar la paginación.
5. Operaciones de datos → **Seleccionar**: desde el array **valor** de `Enumerar_La_Calera`. Mantener exactamente 19 pares: `Fila`→`Fila`; y, para los N=1..6, `SecuenciaPozoN`→`SecuenciaPozoN`, `TPNPozoN`→`TPNPozoN`, `FechaFracPozoN`→`FechaFracPozoN`. Nombrar esta acción `Seleccionar_La_Calera`.
6. Crear otra acción **Seleccionar** idéntica con origen `Enumerar_Bajo_del_Choique` y nombre `Seleccionar_Bajo_del_Choique`.
7. Dos acciones **Redactar**; usar en **Expresión** las siguientes fórmulas (ajustar los nombres internos si Power Automate los altera al duplicar):

   **Redactar_La_Calera**
   ```text
   setProperty(setProperty(setProperty(json('{}'),'id','la-calera'),'lastUpdate',utcNow()),'items',body('Seleccionar_La_Calera'))
   ```

   **Redactar_Bajo_del_Choique**
   ```text
   setProperty(setProperty(setProperty(json('{}'),'id','bajo-del-choique'),'lastUpdate',utcNow()),'items',body('Seleccionar_Bajo_del_Choique'))
   ```

8. GitHub → **Crear un evento de distribución de repositorio**. Usar el **repositorio nuevo**, evento de tipo exacto `update-status`. En `client_payload`, insertar el **objeto completo** de salida de `Redactar_La_Calera` (en expresión: `outputs('Redactar_La_Calera')`). Repetir una segunda acción con `Redactar_Bajo_del_Choique`. **No enviar ambos yacimientos juntos ni serializar `items` como un texto**.
9. Guardar el flujo nuevo y verificar que esté **activado**. No desactivar el original.

## D. Prueba de extremo a extremo

1. Antes de publicar información real, confirmar con los responsables del dato qué registros pueden residir en GitHub. En un sitio GitHub Pages público, cualquier visitante puede leer los JSON.
2. Ejecutar manualmente el flujo desde Power Automate (o activar una modificación de prueba del Excel), revisar **Historial de ejecuciones**. Deben completarse `Enumerar_La_Calera`, `Seleccionar_La_Calera`, `Redactar_La_Calera`, evento GitHub y sus equivalentes de Bajo del Choique.
3. En GitHub > Actions, deben aparecer dos ejecuciones **Actualizar JSON por yacimiento**, con resultado exitoso. Una actualiza `data-la-calera.json` y la otra `data-bajo-del-choique.json`.
4. Abrir los archivos JSON en GitHub, validar que cada uno tenga `id`, `lastUpdate` e `items` y que las dos primeras filas especiales y las etapas estén presentes. El sitio publicado mostrará los registros luego del despliegue de Pages.
5. Probar en el navegador las rutas `?vista=pozos&yacimiento=la-calera`, `?vista=pozos&yacimiento=bajo-del-choique`, `?vista=kpi&yacimiento=todos` y `?vista=movil&yacimiento=todos`.
6. Cambiar una celda de prueba en el Excel y registrar horas de modificación, ejecución de Power Automate, commit de GitHub y aparición en el navegador. La consulta del navegador es **cada 30 s**, pero la latencia total no está garantizada.

## E. Solución de problemas

| Síntoma | Revisión |
| --- | --- |
| No se dispara el flujo | Sitio, biblioteca, ruta, nombre de Excel y activación del flujo. |
| Tabla no encontrada | Nombre exacto de tabla estructurada, no nombre de hoja. |
| Power Automate falla en Seleccionar | Su salida `Desde` debe ser el arreglo `value` de la acción Enumerar correspondiente. |
| GitHub 422 al disparar | Limitar `client_payload` a 65.535 caracteres, validar `event_type` y forma del objeto. |
| GitHub Action falla | Revisar permisos de escritura, `id` permitido y 19 claves por fila. |
| Vista vacía | Inspeccionar la fila de identificación de pozos: nombre en `FechaFracPozoN` y cantidad en `SecuenciaPozoN`. |
| Los datos no aparecen enseguida | Revisar tiempo de actualización en Excel, duración del flujo, commit de Actions y despliegue de Pages. |
| No se actualiza un yacimiento | Revisar el JSON específico y su `lastUpdate`. |

## F. Consideraciones operativas

- `STOCK` se mantiene en el Excel, pero la plataforma actual no tiene un tablero de stock: incorporarlo requerirá modelar y publicar otro JSON.
- No publicar el Excel en GitHub.
- No compartir tokens, contraseñas ni encabezados de autorización en capturas ni mensajes.
- El contenido de `datos_locales.js` es un marcador vacío: abrir `index.html` mediante doble clic sirve para visualizar la interfaz, no para actualizarla en vivo.
