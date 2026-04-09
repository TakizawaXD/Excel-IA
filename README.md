# SmartExcel Architect 🚀

![SmartExcel Logo](file:///C:/Users/Andres%20Taki/.gemini/antigravity/brain/143da214-fa44-403e-9cae-fcc3cd1616ef/smartexcel_logo_modern_1775702216455.png)

**SmartExcel Architect** es una plataforma de hoja de cálculo de última generación construida sobre .NET 9 y WPF, diseñada para ofrecer una experiencia de usuario fluida, un motor de cálculo potente y una estética profesional inspirada en Microsoft Excel 365.

## ✨ Características Principales

### 🧮 Motor de Fórmulas Avanzado (Turing Complete)
- **Funciones Modernas**: Soporte para `LET`, `LAMBDA`, `MAP`, `REDUCE`, `SCAN`, `MAKEARRAY`.
- **Manipulación Dinámica**: `TEXTSPLIT`, `HSTACK`, `VSTACK`, `TEXTBEFORE`, `TEXTAFTER`.
- **Referencias de Rango**: Soporte completo para referencias relativas y rangos (ej: `=SUM(A1:B10)`).
- **Cálculo de Dependencias**: Grafo de dependencias inteligente para recálculo instantáneo.

### 🎨 Interfaz de Usuario Premium
- **Ribbon Fluent Design**: Una cinta de opciones moderna y organizada por pestañas.
- **Cuadrícula de Alto Rendimiento**: Renderizado de bajo nivel mediante `DrawingContext` para manejar miles de celdas sin latencia.
- **Selección de Rango Profesional**: Visuales de alta fidelidad con bordes verdes gruesos y sombreado gris, tal como en Excel 365.
- **Modo Claro Optimizado**: Diseño cómodo y atractivo para largas jornadas de trabajo.

### ⌨️ Interacción y UX
- **Edición en Celda**: Doble clic o F2 para editar directamente sobre la cuadrícula.
- **Entrada Rápida**: Empieza a escribir sobre cualquier celda seleccionada para iniciar la edición instantáneamente.
- **Controlador de Relleno (Auto-fill)**: Arrastra el cuadro verde en la esquina de la selección para replicar datos y fórmulas.
- **Navegación por Teclado**: Soporte completo para flechas, Enter y navegación profesional.

## 🛠️ Requisitos Técnicos

- **Framework**: .NET 9.0
- **UI**: WPF con `WPF-UI` (Fluent Design)
- **Localización**: Soporte para cultura local en formatos numéricos y de fecha.

## 🚀 Cómo Ejecutar el Proyecto

1. Clona el repositorio.
2. Asegúrate de tener instalado el SDK de .NET 9.
3. Ejecuta el siguiente comando desde la raíz del proyecto:

```powershell
dotnet run --project src/SmartExcel.UI/SmartExcel.UI.csproj
```

## 📂 Estructura del Proyecto

- `SmartExcel.Core`: Motor de cálculo, grafo de dependencias y lógica de fórmulas.
- `SmartExcel.Models`: Definiciones de Hojas, Celdas y Coordenadas.
- `SmartExcel.UI`: Interfaz de usuario, ViewModels y controles personalizados.

---

**Desarrollado con ❤️ para contadores y profesionales de datos.**
