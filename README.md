# Sistema de Gestión y Automatización de Auditorías LPA (Layered Process Audits)

Sistema integral desarrollado en **Microsoft Excel**, **Office Scripts (TypeScript)** y **Power Query** para automatizar la programación mensual, el seguimiento de cumplimiento y el control de hallazgos de Auditorías de Proceso por Capas (LPA) en un entorno de manufactura automotriz multiplanta (Planta 2 y Planta 3).

> **Aviso de privacidad:** Todos los nombres de personal, clientes, logotipos y rutas de servidor incluidos en las plantillas de este repositorio han sido completamente anonimizados con datos ficticios con fines demostrativos, conservando intacta la lógica real, la arquitectura y las fórmulas del sistema.

---

## Problema que resuelve

La gestión manual de auditorías LPA entre múltiples plantas, niveles jerárquicos y decenas de estaciones de trabajo suele provocar asignaciones repetitivas, errores de captura en el cálculo de cumplimiento semanal y pérdida de trazabilidad en los hallazgos reportados.

Este sistema resuelve el flujo completo de punta a punta:
1. **Programación aleatoria sin sesgos:** Genera automáticamente calendarios mensuales de 4 o 5 semanas mediante Office Scripts (algoritmo de mezcla *Fisher-Yates*) respetando reglas operativas por nivel y planta.
2. **Cruce automatizado de cumplimiento:** Compara lo programado contra los registros reales centralizados en una base maestra sin duplicar información.
3. **Extracción limpia de hallazgos (ETL):** Filtra automáticamente mediante Power Query únicamente las auditorías con desviaciones reales, descartando respuestas vacías o marcadas como `"N/A"`.

---

## Arquitectura del sistema

```text
                       ┌────────────────────────────────────┐
                       │       LPA_Tabla-Maestra.xlsx       │
                       │  • TablaMaestra (Historial LPA)    │
                       │  • HallazgosSLP2 (7 tablas)        │
                       │  • HallazgosSLP3 (8 tablas)        │
                       └──────────┬──────────────┬──────────┘
                                  │              │
         Fórmulas SUMAPRODUCTO    │              │  Power Query (ETL / Lenguaje M)
         (Conteo de cumplimiento) │              │  (Filtrado mensual de hallazgos)
                                  ▼              ▼
             ┌────────────────────────────────────────────────────┐
             │        Informes Anuales por Planta (2026/2027)     │
             │  • Empleados (Catálogo maestro de auditores)       │
             │  • Programa202X (Sorteo vía Office Scripts .ts)    │
             │  • Hojas Mensuales (KPIs semanales + Hallazgos)    │
             │  • C.P (Conformidad de Proceso por celda/área)     │
             └────────────────────────────────────────────────────┘
```
---

## Requisitos para probar las plantillas localmente

1. Descarga LPA_Tabla-Maestra_Template.xlsx y cualquiera de los informes anuales en la misma carpeta.
2. Abre ambos archivos simultáneamente en Microsoft Excel de escritorio (las referencias estructuradas externas de SUMAPRODUCTO requieren el libro origen abierto en la aplicación de escritorio; en Excel Web mostrarán #¡REF!).
3. Para probar la actualización de hallazgos en Datos → Actualizar todo, reemplaza la ruta genérica del paso Origen en el Editor de Power Query por la ruta local de tu equipo hacia LPA_Tabla-Maestra_Template.xlsx.

Autor: 
Jair Martínez — Ingeniero en Sistemas Computacionales / Inteligencia de Negocios y Ciencia de Datos / Administración de Sistemas

---
