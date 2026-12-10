# Módulo de Rendiciones de Cuenta · Neumann

Web App desarrollada en **Google Apps Script (`HtmlService`)** bajo el estándar visual corporativo **Neumann — Plantas y Equipos Térmicos** (`neumann-webapp-ui`), conectada a los 6 libros de Google Sheets corporativos y en convivencia con AppSheet.

---

## 1. Archivos del Proyecto

| Archivo | Función |
| :--- | :--- |
| `appsscript.json` | Manifiesto V8 (`America/Santiago`, scopes de Sheets, Drive y `MailApp`, acceso `ANYONE_ANONYMOUS` para integración sin login propio). |
| `Code.gs` | Backend Apps Script: lectura cacheada de maestros, guardado 1:N, subida de fotos/firmas/PDF a Drive, creación de entradas de bodega y envío de correos. |
| `Index.html` | Estructura UI completa: Sidebar con logos Neumann y selector único `Oscuro / Claro`, Dashboard KPI + ECharts, Wizard de 6 pasos, Mis Rendiciones, Aprobaciones, Bodega, Informes A4 y Configuración. |
| `Styles.html` | Tokens CSS corporativos, modo Oscuro Ejecutivo / Claro Editorial, tablas y estilos de impresión `@media print` A4. |
| `AppScript.html` | Lógica frontend: autocomplete instantáneo (~4.900 proveedores / ~4.700 productos), cascada de `412_COMPONENTES`, cuentas contables desde `102_SUBCATEGORIAS_PRODUCTOS`, compresión de fotos en `<canvas>`, firmas táctiles/mouse y exportación CSV (`;` + BOM UTF-8). |

---

## 2. Libros de Google Sheets y Carpeta Drive Conectados

| Recurso | ID | Hojas utilizadas |
| :--- | :--- | :--- |
| **680_RENDICIONES** | `1ExRmb_wv8q36U1XCP-BtHyd35zWemzoUod5KGB3Ugr0` | `680_INFORME_RENDICION`, `681_DETALLE_RENDICION` |
| **700_TRABAJADOR** | `1KYJj4G6o4x0IkOGxQ2zA5kOgQD4vbYiKutgaIZFQNUw` | `700_TRABAJADOR` |
| **100_MAESTRO_PRODUCTOS** | `1D67i3qE_m-JqUONiCOzBisnU0pU6f8jo7tiRii78RcI` | `100_MAESTRO_PRODUCTOS`, `102_SUBCATEGORIAS_PRODUCTOS` |
| **500_AUDITORIAS** | `1TvYSd4oPzEMe5Ip5W55j-ReqG1fQdJ2OJi8FP4YnCWw` | `550_PROVEEDORES` |
| **250_DOCUMENTO_ENTRADA** | `1zSg5RRQOpWIiFgJsdcKk2K-IjUfMBOmE_0-qHXsKhi8` | `250_ENTRADA_BODEGA`, `251_DET_ENTRADA_BOD` |
| **410_PROCESO** | `12fsO7gBlRsT2tnph78RXJnEWwKQvjah3q4hp5wS2Lwc` | `411_PROYECTOS`, `412_COMPONENTES` |
| **Carpeta Drive Respaldos** | `16PYlRRbKLTBIdBcDAXaMHuBNgyNRc3HJ` | Subcarpetas automáticas por folio (`SR-YYMMDD-INI`) |

---

## 3. Convivencia con AppSheet (Columnas Nuevas)

Las **17 columnas originales** de `680_INFORME_RENDICION` y `681_DETALLE_RENDICION` se mantienen intactas y en su posición original (respetando incluso `FIRMA APROBADOR` con espacio y `DESCRPCION_PRODUCTO` en `251_DET_ENTRADA_BOD`).

Al final de las hojas de `680_RENDICIONES`, el sistema agrega automáticamente (o desde **Configuración → Verificar / Crear columnas nuevas**):

- **`680_INFORME_RENDICION`:** `ESTADO`, `DIFERENCIA`, `FECHA_APROBACION`, `OBS_APROBACION`, `URL_INFORME_PDF`.
- **`681_DETALLE_RENDICION`:** `FORMA_PAGO`, `MOTIVO`, `SUBCATEGORIA`, `CUENTA_CONTABLE`, `CENTRO_COSTO_NOMBRE`, `SUBCENTRO_COSTO`, `UNIDAD_NEGOCIO`, `SUBUNIDAD_NEGOCIO`, `ID_ENTRADA_BODEGA`, `ESTADO_BODEGA`, `ITEMS_BODEGA_JSON`.

---

## 4. Cómo Desplegar en Google Apps Script

### Opción A: Editor Web de Google Apps Script
1. Abre [script.google.com](https://script.google.com) con la cuenta `info@neumannsa.cl` y crea un nuevo proyecto (o enlázalo al libro `680_RENDICIONES` vía **Extensiones → Apps Script**).
2. En **Configuración del proyecto**, activa **Mostrar el archivo de manifiesto "appsscript.json" en el editor** y pega el contenido de `appsscript.json`.
3. Reemplaza el archivo `Code.gs` por el contenido de `Code.gs`.
4. Crea 3 archivos HTML (`+ → HTML`) con los nombres exactos **`Styles`**, **`Index`** y **`AppScript`**, y pega el contenido de `Styles.html`, `Index.html` y `AppScript.html`.
5. Haz clic en **Implementar → Nueva implementación → Aplicación web**:
   - **Ejecutar como:** `Yo (info@neumannsa.cl)`
   - **Quién tiene acceso:** `Cualquier usuario` (el control de acceso se gestiona en tu portal externo).
6. Autoriza los permisos solicitados la primera vez.

### Opción B: Con `clasp` (CLI)
1. Inicia sesión con `clasp login`.
2. Crea o vincula el proyecto en esta carpeta (`clasp create --type webapp --title "Neumann Rendiciones"` o `clasp clone <SCRIPT_ID>`).
3. Ejecuta `clasp push` y luego `clasp deploy`.

---

## 5. Primeros Pasos Después de Desplegar

1. Ingresa al módulo **Configuración** dentro de la Web App y haz clic en **"Verificar / Crear columnas nuevas en 680_RENDICIONES"**.
2. En el libro `700_TRABAJADOR`, escribe `SI` en la columna **`APROBADOR`** para las jefaturas que aprobarán rendiciones (y verifica que tengan correo en `MAIL`).
3. Presiona **"Actualizar datos"** en el pie del sidebar para recargar la caché.
4. Opcionalmente puedes abrir la Web App pasando parámetros desde tu portal externo:
   - `?vista=rendiciones&rut=109999520` (preselecciona trabajador)
   - `?vista=aprobaciones&id=<ID_INFORME_REND>` (abre directo en la bandeja de aprobación)
