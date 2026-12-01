# Gemini Agente IA para Office 365 (Excel, Word y PowerPoint)

Complemento multi-aplicación para **Microsoft Office 365 en Windows** que integra a **Gemini** como agente activo con herramientas reales de lectura y edición directa en tus documentos.

## Capacidades incluidas

- **Microsoft Excel**:
  - Inspecciona hojas, tablas, selección activa y rangos usados.
  - Escribe tablas de datos y fórmulas dinámicas (`=SUM`, `=AVERAGE`, `=IF`, `=XLOOKUP`, traducidas automáticamente al idioma de tu Excel).
  - Aplica formato ejecutivo (colores, moneda, porcentajes, alineación, bordes y autoajuste).
  - Crea Tablas oficiales de Excel y Gráficos (`ColumnClustered`, `Line`, `Pie`, `BarClustered`, etc.).
- **Microsoft Word**:
  - Lee todo el documento, estructura de encabezados y el texto seleccionado.
  - Inserta documentos e informes ricos en formato HTML (`<h1>`, `<h2>`, listas, negritas, citas).
  - Mejora, traduce o resume el texto seleccionado reemplazándolo directamente.
  - Busca/reemplaza términos e inserta tablas estilizadas.
- **Microsoft PowerPoint**:
  - Inspecciona todas las diapositivas y textos existentes.
  - Diseña presentaciones completas con plantillas visuales limpias (`title_cover`, `kpi_cards`, `two_columns`, `title_and_bullets`, `section_header`).
  - Edita textos de diapositivas existentes o agrega cuadros y formas a medida.

---

## Opción 1: Uso inmediato en tu PC (1 clic)

1. Obtén tu API Key gratuita en [Google AI Studio](https://aistudio.google.com/app/api-keys).
2. Haz doble clic en cualquiera de los accesos directos incluidos en esta carpeta:
   - **`Iniciar en Excel.bat`**
   - **`Iniciar en Word.bat`**
   - **`Iniciar en PowerPoint.bat`**
3. La primera vez, Windows te pedirá permiso para instalar el certificado HTTPS local de desarrollo de Office (`localhost`). Haz clic en **Sí**.
4. Se abrirá automáticamente la aplicación de Office elegida. En la pestaña **Inicio (Home)** verás el botón **Abrir Gemini** dentro del grupo **Gemini IA**.
5. Haz clic en **Abrir Gemini**, pega tu API Key en el panel de conexión y comienza a pedirle tareas.

> **Nota:** Si ya abriste una aplicación (por ejemplo Excel) y el servidor sigue encendido, también puedes abrir Word o PowerPoint ejecutando `npm run sideload:word` o `npm run sideload:powerpoint`. Cuando termines de trabajar, puedes ejecutar **`Detener Complemento.bat`**.

---

## Opción 2: Dejarlo fijo para siempre (sin abrir terminal)

Si quieres que el botón **Abrir Gemini** esté siempre disponible en Excel, Word y PowerPoint sin tener una ventana de servidor abierta:

1. Compila la carpeta de producción:
   ```powershell
   npm run build
   ```
2. Sube gratis la carpeta `dist/` a cualquier hosting estático con HTTPS (por ejemplo **Cloudflare Pages**, **Netlify Drop** o **GitHub Pages**).
3. Genera el manifiesto de producción con la URL que te dieron:
   ```powershell
   node scripts/create-prod-manifest.mjs https://tu-proyecto.pages.dev
   ```
4. Crea una carpeta en tu PC (por ejemplo `C:\ComplementosOffice`), copia adentro `manifest.prod.xml`, haz clic derecho en la carpeta -> **Propiedades -> Uso compartido -> Compartir** con tu usuario y copia la ruta de red (ej. `\\TU-PC\ComplementosOffice`).
5. Abre Excel (solo necesitas configurarlo en una app):
   - Ve a **Archivo -> Opciones -> Centro de confianza -> Configuración del Centro de confianza -> Catálogos de complementos de confianza**.
   - Pega la ruta `\\TU-PC\ComplementosOffice`, haz clic en **Agregar catálogo**, marca la casilla **Mostrar en el menú** y acepta.
6. Reinicia Excel, Word o PowerPoint -> ve a **Insertar -> Mis complementos -> Carpeta compartida** -> selecciona **Gemini Agente IA** y pulsa **Agregar**. ¡Quedará anclado en tu pestaña **Inicio**!
