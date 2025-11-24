# Sistema de Gestión Financiera Personal - Excel Profesional

Sistema completo y profesional para el control de finanzas personales mensuales, generado automáticamente con Python y listo para usar en Excel o Google Sheets.

## Características Principales

### 📊 Dashboard Interactivo
- Vista general con KPIs principales
- Indicadores de Total Ingresos, Total Gastos, Saldo Neto y % de Ahorro
- Resumen de últimos 3 meses
- Actualización automática de todos los indicadores

### 💰 Hoja de Ingresos
- 7 categorías de ingresos predefinidas:
  - Salario Principal
  - Salario Secundario/Pareja
  - Ingresos Freelance
  - Bonos y Comisiones
  - Inversiones y Dividendos
  - Alquileres e Inmuebles
  - Otros Ingresos
- Seguimiento mensual completo (12 meses)
- Total anual automático por categoría
- Totales mensuales y anuales

### 🏠 Hoja de Gastos Fijos
- 14 categorías de gastos fijos:
  - Arriendo/Hipoteca
  - Servicios (Electricidad, Agua, Gas, Internet)
  - Créditos (Vivienda, Automotriz, Tarjetas)
  - Seguros (Vivienda, Vehículo, Vida/Salud)
  - Colegiaturas/Educación
  - Suscripciones Digitales
  - Otros Gastos Fijos
- Cálculos automáticos mensuales y anuales
- Formato con colores distintivos

### 🛒 Hoja de Gastos Variables
- 16 categorías de gastos variables:
  - Alimentación y Supermercado
  - Restaurantes y Delivery
  - Transporte y Combustible
  - Entretenimiento
  - Ropa y Calzado
  - Salud y Medicamentos
  - Belleza y Cuidado Personal
  - Deportes y Gimnasio
  - Viajes y Turismo
  - Regalos y Celebraciones
  - Mascotas
  - Mantenimiento del Hogar
  - Tecnología y Electrónicos
  - Educación y Cursos
  - Donaciones y Caridad
  - Otros Gastos Variables
- Seguimiento detallado mensual
- Totales automáticos

### 📈 Hoja de Resumen Mensual
- Comparativa completa Ingresos vs Gastos
- Cálculo automático del Saldo Neto mensual
- Porcentaje de ahorro mensual y anual
- Gráficos de evolución mensual (Barras)
- Proyección anual basada en datos actuales

## Instalación y Uso

### Requisitos Previos
- Python 3.7 o superior
- pip (gestor de paquetes de Python)

### Instalación

1. Clona o descarga este repositorio:
```bash
git clone <url-del-repositorio>
cd financial-app
```

2. Instala las dependencias:
```bash
pip install -r requirements.txt
```

### Generar el Archivo Excel

Ejecuta el script generador:
```bash
python3 generador_finanzas.py
```

Esto creará el archivo `Control_Finanzas_Personal.xlsx` en el directorio actual.

## Cómo Usar el Excel

### Paso 1: Abre el Archivo
- Abre el archivo `Control_Finanzas_Personal.xlsx` con:
  - Microsoft Excel (Windows/Mac)
  - Google Sheets (sube el archivo)
  - LibreOffice Calc (Linux)
  - Apple Numbers

### Paso 2: Revisa el Dashboard
- La primera hoja "Dashboard" muestra la vista general
- Aquí verás tus KPIs principales y el resumen de últimos 3 meses
- Todos los valores están en $0 hasta que ingreses tus datos

### Paso 3: Ingresa tus Ingresos
1. Ve a la hoja "Ingresos"
2. En las columnas de cada mes (Enero a Diciembre), ingresa tus ingresos por categoría
3. Los totales se calculan automáticamente
4. Puedes agregar o quitar categorías según necesites

### Paso 4: Registra tus Gastos Fijos
1. Ve a la hoja "Gastos Fijos"
2. Ingresa los gastos recurrentes mensuales (arriendo, servicios, créditos, etc.)
3. Los totales se actualizan automáticamente

### Paso 5: Registra tus Gastos Variables
1. Ve a la hoja "Gastos Variables"
2. Ingresa los gastos discrecionales del mes
3. Actualiza mes a mes según tus gastos reales

### Paso 6: Analiza tu Situación Financiera
1. Ve a la hoja "Resumen Mensual" para ver:
   - Comparativa de ingresos vs gastos
   - Tu saldo neto mensual (disponible para ahorro/inversión)
   - Porcentaje de ahorro
   - Gráficos de evolución
2. Revisa el Dashboard para una vista rápida de tus finanzas anuales

## Características Técnicas

### Fórmulas Automáticas
- Todas las sumas y cálculos son automáticos
- Las hojas están interconectadas mediante referencias
- El Dashboard se actualiza en tiempo real

### Formato Profesional
- **Verde**: Ingresos y saldos positivos
- **Rojo**: Gastos totales
- **Naranja**: Gastos variables
- **Azul**: Indicadores neutrales y saldo neto

### Gráficos Incluidos
- Gráfico de barras en "Resumen Mensual" (Evolución Ingresos vs Gastos)
- Colores profesionales y fácil interpretación

## Personalización

### Agregar Categorías
Puedes agregar más categorías en cualquier hoja:
1. Inserta una fila nueva antes de la fila de TOTAL
2. Escribe el nombre de la categoría
3. Las fórmulas de totales se ajustarán automáticamente

### Cambiar Colores
Si quieres personalizar los colores, edita las variables en el script Python:
- `color_header`: Color de encabezados
- `color_ingreso`: Color para ingresos
- `color_gasto`: Color para gastos
- `color_neutral`: Color neutro
- `color_destacado`: Color de énfasis

Luego vuelve a ejecutar el script.

### Adaptar Moneda
El formato actual es `$#,##0.00` (dólares). Para cambiar:
1. En Excel, selecciona las celdas con moneda
2. Formato de celdas > Moneda
3. Selecciona tu moneda (EUR, MXN, COP, etc.)

## Uso con Google Sheets

Para usar este archivo en Google Sheets:

1. Ve a Google Drive (drive.google.com)
2. Sube el archivo `Control_Finanzas_Personal.xlsx`
3. Haz clic derecho > Abrir con > Google Sheets
4. El archivo se convertirá automáticamente
5. Todas las fórmulas y formato se conservarán

**Nota**: Los gráficos pueden necesitar ajustes menores al convertir a Google Sheets.

## Consejos para una Buena Gestión Financiera

1. **Actualiza regularmente**: Ingresa tus datos al menos una vez al mes
2. **Sé realista**: Registra todos los gastos, incluso los pequeños
3. **Analiza tendencias**: Revisa el "Resumen Mensual" para identificar patrones
4. **Establece metas**: Usa el % de ahorro como objetivo a mejorar
5. **Ajusta presupuesto**: Si tus gastos superan ingresos, identifica dónde recortar
6. **Planifica futuro**: Usa los datos históricos para proyectar gastos futuros

## Estructura de Archivos

```
financial-app/
│
├── generador_finanzas.py          # Script generador de Excel
├── requirements.txt                # Dependencias de Python
├── README.md                       # Esta documentación
└── Control_Finanzas_Personal.xlsx # Archivo Excel generado
```

## Soporte y Contribuciones

Si encuentras algún error o tienes sugerencias de mejora:
1. Reporta el problema describiendo el error
2. Propón nuevas características que te gustaría ver
3. Contribuye con mejoras al código

## Licencia

Este proyecto es de código abierto y puede ser usado libremente para gestión financiera personal.

---

**Creado con Python y openpyxl**

¡Que tengas un excelente control de tus finanzas! 💰📊
