# Andina Industrial · Dashboard corporativo

Dashboard interactivo de una sola página que convierte un libro de Excel con datos corporativos en una vista ejecutiva: panorama financiero con filtros, análisis de ventas, personas, operación, proyectos estratégicos y expedientes individuales de empleados.

Funciona **sin internet y sin instalar nada**: es un único archivo HTML que se abre con doble clic.

se puede visitar en este link:   https://ecocultura.github.io/dashobard-empresa-demo/

> [!IMPORTANT]
> ## ⚠️ Datos 100 % ficticios
> **Andina Industrial S.A.S. no existe.** Todos los datos de este repositorio (empresa, empleados, clientes, ventas, finanzas, proyectos, cifras, fechas, nombres y cargos) fueron **generados sintéticamente** con fines de demostración, práctica de análisis de datos y visualización.
>
> - No corresponden a ninguna empresa, persona, cliente o proyecto real.
> - Cualquier parecido con nombres de personas o empresas reales es **pura coincidencia**.
> - Las cifras no deben usarse para tomar decisiones de negocio, inversión ni de recursos humanos.
> - Los hallazgos que muestra el dashboard (atrasos, rotación, márgenes, etc.) son propiedades de datos inventados, no conclusiones sobre ninguna organización.

---

## Vista previa

| Panorama general (con filtros) | Análisis detallado |
|---|---|
| ![Panorama general](docs/img/01-panorama.png) | ![Análisis detallado](docs/img/02-analisis.png) |

| Proyectos estratégicos | Ficha de un proyecto |
|---|---|
| ![Proyectos](docs/img/03-proyectos.png) | ![Ficha de proyecto](docs/img/04-ficha-proyecto.png) |

| Diagnóstico de proyectos | Expediente de empleado |
|---|---|
| ![Diagnóstico](docs/img/05-diagnostico.png) | ![Expediente](docs/img/06-expediente-empleado.png) |

## ¿Qué contiene?

El dashboard tiene cuatro pestañas:

### 1. Panorama general
- **Filtros dinámicos** de período (atajos o rango libre), comparación (período anterior o mismo período del año anterior) y vista por mes o trimestre.
- Seis indicadores financieros con variación frente a la comparación: ingresos, utilidad bruta, EBITDA, utilidad neta, gastos operativos y ventas facturadas. Al hacer clic en uno, el gráfico principal cambia.
- Gráfico de evolución, márgenes, **cascada** de ingresos a utilidad neta y estado de resultados resumido.
- Ejecución presupuestal por mes y por área.
- Descripción de la empresa y alertas calculadas automáticamente.

### 2. Análisis detallado
- **Ventas 2026:** por mes, canal, categoría, sector, clientes y productos.
- **Personas:** headcount, sedes, contratos, desempeño, motivos de retiro y costo de personal por área.
- **Operación y riesgos:** cartera por cobrar y mora, inventario con alertas de reabastecimiento y ejecución presupuestal.

### 3. Proyectos estratégicos
- Tarjetas compactas clicables con **código de urgencia** (Crítico, Alto, Medio, Bajo) y vista de **cronograma**.
- **Ficha por proyecto** con motivos del código, avance real vs. esperado, presupuesto y costo proyectado, historial del área responsable y preguntas clave.
- **Vista de diagnóstico** que cruza los proyectos con datos de personal, presupuesto y finanzas del área para explorar qué distingue a los que van bien de los que van mal.

### 4. Empleados
- Directorio con búsqueda y filtros por área, sede, estado y contrato.
- **Expediente** por persona: ubicación en la organización, datos personales, vinculación, compensación (comparada con su área y cargo), desempeño y capacitaciones. Se puede imprimir o guardar como PDF.

## Cómo usarlo

1. Descarga o clona el repositorio.
2. Abre `Dashboard_Andina_Industrial.html` en cualquier navegador moderno (Chrome, Edge, Firefox, Safari).

No requiere servidor, conexión a internet ni dependencias: los datos del Excel ya van incorporados dentro del HTML.

## Cómo regenerarlo desde el Excel

Si modificas el libro de Excel, vuelve a generar el dashboard:

```bash
pip install pandas openpyxl
python generar_dashboard.py Andina_Industrial_Datos_Corporativos.xlsx
```

Si el archivo Excel está en la misma carpeta y se llama igual, puedes omitir el argumento. El script lee el libro, calcula los agregados y escribe `Dashboard_Andina_Industrial.html` en la carpeta actual.

> El script espera la estructura de hojas y columnas descrita abajo. Si cambias nombres de hojas o columnas, habrá que ajustarlo.

## Estructura del repositorio

```
.
├── Dashboard_Andina_Industrial.html          # Dashboard listo para abrir
├── generar_dashboard.py                      # Lee el Excel y regenera el HTML
├── Andina_Industrial_Datos_Corporativos.xlsx # Datos ficticios de origen
├── docs/img/                                 # Capturas usadas en este README
└── README.md
```

## Datos de origen

El libro de Excel contiene 14 hojas con datos ficticios:

| Hoja | Contenido |
|---|---|
| `Resumen` | Ficha corporativa y cifras generales |
| `Áreas_Gerencia` | 10 áreas, gerentes, headcount y presupuestos |
| `Empleados` | 375 empleados con cargo, sede, contrato, salario y estado |
| `Evaluaciones_Desempeño` | Evaluación 2025 por empleado |
| `Retiros_Rotación` | 46 retiros con motivo y cargo |
| `Capacitaciones` | Cursos 2026, horas, costo y satisfacción |
| `Finanzas_PyG_Mensual` | Estado de resultados mensual, 24 meses (dic-2024 a nov-2026) |
| `Presupuesto_vs_Real` | Presupuesto y ejecución por área y mes (2026) |
| `Productos` | Catálogo de 20 referencias |
| `Clientes` | 80 clientes empresariales |
| `Ventas_2026` | 2.200 facturas |
| `Inventario` | Stock por producto y bodega |
| `Cartera_CxC` | Cuentas por cobrar y mora |
| `Proyectos_Estratégicos` | 12 proyectos con fechas, presupuesto, gasto y avance |

## Metodología (resumen)

**Código de urgencia de proyectos.** Es un cálculo propio sobre las fechas, el avance y el gasto de cada proyecto; **no usa** la columna «Semáforo» del Excel. Suma puntos por plazo vencido (y días de atraso), avance por debajo del cronograma, poco tiempo restante con mucho alcance pendiente y gasto superior al avance. Resultado: Crítico (6 o más puntos), Alto (4–5), Medio (2–3) o Bajo (0–1). Las reglas completas están en un desplegable dentro de la pestaña de proyectos.

**Diagnóstico cruzado.** Compara los proyectos críticos/altos con los medios/bajos usando factores del plan del proyecto y del área responsable (rotación, desempeño, capacitación, ejecución presupuestal, carga). Es un análisis exploratorio: con solo 12 proyectos, las relaciones que aparecen son **pistas para investigar, no causas probadas**.

**Costo proyectado al cierre.** Proyección lineal: gasto acumulado ÷ avance. Con avances bajos es solo una referencia.

## Limitaciones conocidas

- Los datos son sintéticos: algunos patrones son artefactos de cómo se generaron, no fenómenos reales.
- El Excel solo enlaza cada proyecto con un área y su gerente; no hay equipo, horas ni hitos por proyecto. El cruce es con el contexto del **área**, no con el equipo del proyecto.
- El presupuesto vs. ejecución y el detalle de facturas solo cubren 2026 (enero a noviembre).
- El detalle de facturas 2026 equivale a cerca de la mitad de los ingresos 2026 del estado de resultados, y su margen bruto (~28 %) no coincide con el del P&G (~38 %).
- El avance de los proyectos se conoce solo a la fecha de corte; no existe historial mensual de avance.

## Tecnología

- HTML, CSS y JavaScript puros, sin librerías ni CDN.
- Gráficos en SVG generados en el navegador.
- Python (`pandas`, `openpyxl`) solo para regenerar el archivo desde el Excel.
- Tema claro/oscuro automático según el sistema.

## Licencia

*Pendiente de definir por el autor.* Se sugiere una licencia permisiva como **MIT** para el código; recuerda que los datos son ficticios y pueden usarse libremente con fines educativos y de demostración.

## Créditos

Proyecto de demostración creado con ayuda de [Claude](https://claude.ai) (Anthropic).
