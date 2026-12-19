# Mi Cartera de Seguros (GitHub Pages + Apps Script + Google Sheets)

Sistema liviano para gestionar tu cartera de seguros a partir de las interfaces de **Paraná Seguros (GLM)**:
- Fusiona automáticamente **Auto/Moto + Seguro de Vida Individual** (tanto en el CSV de Emisión como en el XML de Cobranza).
- Incluye los ramos `12`, `22` y `24` como **Riesgos Varios**.
- Prioriza datos de contacto normalizados (`Telefono`, `TelefonoWA` en formato `549...`, `Email`, `OptInAvisos`, `NotasContacto`) para el futuro módulo de avisos y envío de documentación.

## Puesta en marcha (5 minutos)

### 1. Crear la base en Google Sheets
1. Creá una hoja de cálculo nueva en Google Sheets (ej. `Cartera Seguros DB`).
2. Abrí **Extensiones → Apps Script**.
3. Borrá el contenido de `Code.gs` y pegá todo el archivo `Code.gs`.
4. (Opcional recomendado) Definí una clave en `const API_TOKEN = 'tu-clave';`.
5. Seleccioná la función `setupDatabase` arriba y tocá **Ejecutar** (aceptá los permisos). Esto crea las 6 pestañas automáticamente: `Clientes`, `Polizas`, `Riesgos_Vehiculos`, `Operaciones`, `Cobranzas`, `Log_Importaciones`.

### 2. Publicar la API (Web App)
1. En Apps Script: **Implementar → Nueva implementación → Aplicación web**.
2. Configurar:
   - **Ejecutar como:** Yo
   - **Quién tiene acceso:** Cualquier usuario
3. Copiá la URL que termina en `/exec`.

### 3. Subir la web a GitHub Pages
1. Creá un repositorio en GitHub (ej. `cartera-seguros`).
2. Subí el archivo `index.html` a la raíz del repo.
3. En **Settings → Pages**, activá la rama `main` y carpeta `/ (root)`.
4. Abrí tu URL de GitHub Pages, entrá a **Configuración**, pegá la URL `/exec` (y tu `API_TOKEN` si definiste uno) y tocá **Guardar y probar conexión**.

### 4. Orden recomendado al importar
1. Primero subí el **CSV de Emisión** (carga clientes, contactos, pólizas, vehículos y el mapa interno `PolizaVidaVinculada`).
2. Después subí el **XML de Cobranza** (fusiona los pagos de Vida usando `<asociada>` y resuelve cualquier Nota de Crédito huérfana usando `PolizaVidaVinculada`).
