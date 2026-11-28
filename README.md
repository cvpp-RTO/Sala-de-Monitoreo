# SALA / OPS v5.1 — implementación Teams → Power Automate → GitHub

Este directorio contiene **solo los archivos aptos para iniciar el repositorio**. Los dos JSON y `datos_locales.js` fueron vaciados deliberadamente: **NO contienen información real de pozos**.

## Qué incluye
- `index.html`, `styles.css`, `app.js`: visualizador de Estado de pozos, KPI configurables y Vista móvil.
- `data-la-calera.json`, `data-bajo-del-choique.json`: archivos iniciales vacíos, que GitHub Actions reemplazará.
- `datos_locales.js`: copia local vacía (abrir `index.html` desde el equipo no sincroniza Teams).
- `.github/workflows/actualizar-datos.yml`: recibe dos eventos `repository_dispatch` de tipo `update-status` y actualiza el JSON correspondiente.
- `GUIA_IMPLEMENTACION.md`: configuración detallada de GitHub y Power Automate.

## Secuencia recomendada
1. Mantener el Excel con dos hojas **solo en Teams**: `Tablero_Sala_2_Yacimientos_PowerAutomate.xlsx`.
2. Crear un **repositorio nuevo**, sin afectar `Benajavl/Alertas`.
3. Subir **el contenido de este directorio, incluyendo `.github/workflows`**, a la raíz del repositorio.
4. Confirmar autorización para publicar datos operativos si el repositorio y GitHub Pages son públicos. La publicación del sitio estático y del JSON hará públicos esos datos.
5. Duplicar o crear un flujo nuevo en Power Automate, leyendo las dos tablas y enviando dos eventos por separado.
6. Validar dos commits distintos en Actions, uno por yacimiento, y que la aplicación consulta ambos JSON cada 30 s.

**Importante**: la lectura cada 30 segundos es del navegador hacia los JSON publicados. SharePoint, Power Automate, GitHub Actions y GitHub Pages pueden añadir minutos de latencia. No es un sistema de adquisición continua de campo.

**Límite**: `repository_dispatch` admite un `client_payload` de hasta 65.535 caracteres. Separar yacimientos reduce el volumen, pero hay que verificarlo después de introducir datos reales.
