# Simulador de Ocupación de Ubicaciones en Almacén

Aplicación web local (sin backend complejo) para cargar un Excel de ubicaciones, visualizar el mapa del almacén, simular entradas de mercancía y exportar resultados.

## Estructura

- `index.html`: entrada principal.
- `src/app.js`: lógica React (carga, visualización, simulación, KPI, exportaciones).
- `data/ejemplo_ubicaciones.csv`: plantilla de datos para pruebas.

## Ejecución local

1. Abre `index.html` en un navegador moderno (Chrome/Edge/Firefox).
2. Carga un archivo Excel (`.xlsx`/`.xls`) con columnas:
   - `codigo`
   - `estado` (`ocupada`, `vacia`, `bloqueada`, `inhabilitada`)
   - `familia`
   - `ocupacion` (opcional)
   - `capacidad` (opcional)

## Reglas implementadas

- Detección de código con regex:
  - `SU-XX-XX-XX-XX`
  - `EST-XX-XX-XX-XX`
- Baja Rotación (BR): pasillos `EST-12`, `EST-13`, `EST-14`, `EST-15` por defecto.
- Capacidad:
  - `SU`: configurable, con override alturas 02 y 03 = 2 por defecto.
  - `EST`: 1 palet por ubicación (configurable).
  - `BR`: 1 caja/contenedor por ubicación.
- Asignación simulada:
  1. Respeta bloqueadas/inhabilitadas.
  2. Respeta tipo deseado y pasillos permitidos/excluidos.
  3. Prioriza familia igual y luego vacías.
  4. Evita mezclar familias si la regla está desactivada.

## Módulos UX/UI incluidos

- Tarjetas KPI superiores.
- Panel de carga Excel.
- Formulario de simulación.
- Filtros dinámicos (tipo, pasillo, familia, estado).
- Mapa matricial por pasillo con zoom y tooltips.
- Doble clic en celda para bloquear/desbloquear.
- Gráfico de ocupación por familia.

## Exportaciones

- `resultado_simulacion.xlsx`
- `mapa_almacen.pdf`

## Consideraciones

- Configuración guardada en `localStorage` (`warehouse_config_v1`).
- La aplicación usa CDNs (Tailwind, React, SheetJS, Chart.js, jsPDF, html2canvas).
- Para uso corporativo offline estricto, descargar dependencias y referenciarlas localmente.
