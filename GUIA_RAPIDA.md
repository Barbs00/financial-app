# 🚀 GUÍA RÁPIDA DE USO

## Ya está todo listo! ✅

El commit y push ya fueron realizados automáticamente a la rama:
`claude/finance-tracker-spreadsheet-019V1R6V9K3zZhEyLotpAn94`

## Cómo empezar a usar tu control de finanzas

### OPCIÓN 1: Google Sheets (RECOMENDADO - MÁS FÁCIL)

1. **Descarga el archivo Excel de tu repositorio**
   - Ve a tu repositorio en GitHub
   - Busca el archivo `Control_Finanzas_Personal.xlsx`
   - Descárgalo a tu computadora

2. **Sube a Google Drive**
   - Ve a [Google Drive](https://drive.google.com)
   - Arrastra el archivo Excel a Google Drive
   - Haz clic derecho sobre el archivo
   - Selecciona "Abrir con → Google Sheets"

3. **¡Listo! Ahora puedes:**
   - Editar desde cualquier dispositivo (computadora, tablet, celular)
   - Los cambios se guardan automáticamente
   - Compartir con tu pareja/familia si manejan finanzas juntos

---

### OPCIÓN 2: Microsoft Excel

1. **Descarga el archivo**
   - Desde tu repositorio, descarga `Control_Finanzas_Personal.xlsx`

2. **Abre con Excel**
   - Doble clic en el archivo
   - Se abrirá en Microsoft Excel

3. **Guarda tus cambios**
   - Archivo → Guardar (cada vez que actualices datos)

---

## 📝 Cómo usarlo día a día

### PASO 1: Abre el Dashboard
- Es la primera hoja que verás
- Muestra tus totales anuales y KPIs principales
- Al inicio todo estará en $0 (esto es normal)

### PASO 2: Registra tus Ingresos
1. Ve a la pestaña **"Ingresos"**
2. Busca el mes actual (por ejemplo: Noviembre)
3. Ingresa tus ingresos en cada categoría:
   ```
   Salario Principal:           $2,500.00
   Ingresos Freelance:          $300.00
   Otros Ingresos:              $50.00
   ```
4. El TOTAL se calcula automáticamente ✅

### PASO 3: Registra tus Gastos Fijos
1. Ve a la pestaña **"Gastos Fijos"**
2. En el mes actual, ingresa:
   ```
   Arriendo/Hipoteca:           $800.00
   Servicios - Electricidad:    $60.00
   Servicios - Internet:        $45.00
   Crédito Automotriz:          $250.00
   Seguros:                     $100.00
   ```
3. El TOTAL se calcula solo ✅

### PASO 4: Registra tus Gastos Variables
1. Ve a la pestaña **"Gastos Variables"**
2. Ingresa tus gastos del mes:
   ```
   Alimentación y Supermercado: $400.00
   Restaurantes y Delivery:     $150.00
   Transporte:                  $80.00
   Entretenimiento:             $100.00
   Ropa:                        $75.00
   ```
3. El TOTAL se suma automáticamente ✅

### PASO 5: Revisa tu Situación Financiera

**Ve a "Resumen Mensual":**
- Verás cuánto ganaste este mes
- Verás cuánto gastaste este mes
- Verás tu **SALDO NETO** (lo que te sobró)
- Verás tu **% de Ahorro**

**Vuelve al Dashboard:**
- Verás tus totales anuales actualizados
- Verás el resumen de los últimos 3 meses

---

## 💡 Consejos para el primer mes

### Empieza simple:
1. **Primer día**: Registra tus ingresos del mes actual
2. **Durante el mes**: Ve anotando tus gastos conforme los haces
3. **Fin de mes**: Revisa el Resumen Mensual para ver cómo te fue

### Guarda tus recibos/facturas:
- Cuando compres algo, anótalo ese mismo día
- Usa las notas del celular si no tienes el Excel a mano
- Al final del día, actualiza el Excel

### Revisa semanalmente:
- Cada semana, revisa cuánto llevas gastado
- Compara con lo que te queda del mes
- Ajusta tus gastos si es necesario

---

## 🔧 Si quieres personalizar el Excel

### Agregar más categorías:
1. En cualquier hoja (Ingresos o Gastos)
2. Inserta una fila ANTES de la fila "TOTAL"
3. Escribe el nombre de tu categoría
4. Las fórmulas se ajustan solas

### Cambiar la moneda:
- Si usas MXN, EUR, COP, etc.:
  1. Selecciona todas las celdas con $
  2. Formato de celdas → Moneda
  3. Elige tu moneda

### Regenerar el Excel desde cero:
- Si quieres modificar colores, diseño, o estructura:
  ```bash
  python3 generador_finanzas.py
  ```
- Esto creará un nuevo archivo Excel

---

## ❓ Preguntas Frecuentes

**¿Tengo que llenar todos los meses de una vez?**
No. Empieza con el mes actual y ve llenando mes a mes.

**¿Puedo usar esto en mi celular?**
Sí, si lo subes a Google Sheets puedes editarlo desde la app de Google Sheets.

**¿Se puede compartir con mi pareja?**
Sí, en Google Sheets puedes compartirlo y ambos pueden editarlo.

**¿Qué pasa si me equivoco al ingresar un número?**
Simplemente edita la celda y corrígelo. Las fórmulas se actualizan solas.

**¿Puedo agregar más categorías?**
Sí, solo inserta una fila nueva antes de la fila de TOTAL.

---

## 📊 Ejemplo Real

Imagina que es **Noviembre 2024**:

### Tus Ingresos:
- Salario: $2,500
- Freelance: $300
- **TOTAL INGRESOS: $2,800**

### Tus Gastos Fijos:
- Arriendo: $800
- Servicios: $150
- Créditos: $350
- **TOTAL FIJOS: $1,300**

### Tus Gastos Variables:
- Comida: $400
- Transporte: $100
- Entretenimiento: $150
- Otros: $250
- **TOTAL VARIABLES: $900**

### RESULTADO:
- **TOTAL GASTOS: $2,200** ($1,300 + $900)
- **SALDO NETO: $600** ($2,800 - $2,200)
- **% DE AHORRO: 21.4%** ($600 / $2,800)

¡Esto significa que ahorraste $600 este mes! 🎉

---

## 🎯 Objetivo

El objetivo es que al final de cada mes sepas:
- ✅ Cuánto ganaste
- ✅ Cuánto gastaste
- ✅ Cuánto te sobró (o faltó)
- ✅ En qué gastaste más
- ✅ Si puedes ahorrar/invertir

---

**¡Empieza hoy mismo! Descarga el Excel y registra tus ingresos del mes actual.**
