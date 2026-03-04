# 🍬 Paradise Sucre — Sistema de Gestión Comercial en Excel

> Sistema integral de gestión comercial desarrollado en Microsoft Excel con macros VBA, fórmulas avanzadas y tablas dinámicas. Proyecto técnico presentado en **Techno Bosco 2022** — Institución Educativa Don Bosco, Popayán, Cauca.

---

## 📋 Descripción

**Paradise Sucre** es un sistema de gestión comercial completo para una tienda de dulces, construido íntegramente en Excel. Permite administrar productos, clientes, vendedores, cotizaciones y facturación, generando informes automáticos de ventas mensuales y anuales sin necesidad de software adicional.

---

## ✨ Funcionalidades

| Módulo | Descripción |
|--------|-------------|
| **Menú principal** | Navegación centralizada entre todos los módulos del sistema |
| **Productos** | Registro de inventario con control automático de stock |
| **Vendedores** | Gestión de datos del equipo de ventas y comisiones |
| **Clientes** | Base de datos de clientes con historial de pagos acumulados |
| **Cotizaciones** | Generación automática de cotizaciones por cliente con búsqueda por NIT |
| **Factura Detalle** | Registro completo de cada transacción de venta |
| **Informe Anual** | Resumen de ventas mensuales con gráficos |
| **Informe Dinámico** | Tabla dinámica interactiva con filtros por cantidad y producto |
| **Innovación** | Ranking de clientes con valoración y análisis discriminado |
| **Productos Dinámicos** | Búsqueda y visualización de producto por código |

---

## 🛠️ Tecnologías y Fórmulas Utilizadas

- **Microsoft Excel** (formato `.xlsm` con macros habilitadas)
- **Fórmulas avanzadas:**
  - `SUMIF` — Cálculo automático de ventas y pagos por cliente/producto
  - `VLOOKUP` — Búsqueda de datos de clientes y productos por código
  - `IFS` — Lógica condicional para control de stock (evita valores negativos)
  - `CONCATENATE` — Construcción automática de nombres completos
- **Tablas Dinámicas** — Análisis de ventas por producto, cliente y período
- **Power Query** — Automatización de reportes y transformación de datos
- **Macros VBA** — Navegación entre hojas y automatización de procesos
- **Rangos con nombre** — Para referencias dinámicas entre hojas (`CodigoFD`, `NIT`, `Cantidad`, etc.)

---

## 📁 Estructura del Archivo

```
PARADISE_SUCRE.xlsm
├── Menú                  → Panel de navegación principal
├── Productos             → Inventario y control de stock
├── Vendedores            → Datos del equipo de ventas
├── Clientes              → Base de datos de clientes
├── Cotizaciones          → Generación de cotizaciones
├── FacturaDetalle        → Registro de transacciones
├── Informe Anual         → Resumen de ventas mensuales
├── InformeDinamico       → Tabla dinámica de ventas
├── Innovación            → Ranking y análisis de clientes
└── Productos Dinámicos   → Buscador de productos por código
```

---

## 🚀 Cómo usar

1. **Descarga** el archivo `PARADISE_SUCRE.xlsm`
2. **Abre** el archivo en Microsoft Excel (versión 2016 o superior recomendada)
3. **Habilita las macros** cuando Excel lo solicite (necesario para la navegación)
4. **Accede** desde el **Menú principal** a cualquier módulo del sistema
5. Para registrar una venta, ve a **FacturaDetalle** e ingresa los datos — el stock y los informes se actualizan automáticamente

> ⚠️ **Importante:** Este archivo requiere macros habilitadas para funcionar correctamente. No abrir en Google Sheets ya que las macros VBA y algunas fórmulas no son compatibles.

---

## 📊 Capturas de Pantalla

> *Agrega aquí capturas de pantalla del sistema: el menú principal, una cotización generada, el informe anual, etc.*

---

## 🎯 Contexto del Proyecto

Este sistema fue desarrollado como **proyecto técnico** para la feria de tecnología **Techno Bosco 2022** de la Institución Educativa Don Bosco, Popayán, Cauca. El objetivo era demostrar el uso de Excel como herramienta de gestión empresarial real, aplicando lógica de programación, automatización y análisis de datos sin depender de software especializado.

---

## 👨‍💻 Autor

**Daniel Camayo Díaz**  
Aprendiz — Técnico en Programación de Software, SENA  
Popayán, Cauca, Colombia  
📧 diazdc23@gmail.com

---

## 📄 Licencia

Este proyecto es de uso educativo. Desarrollado en el marco académico de la Institución Educativa Don Bosco — Popayán, 2022.
