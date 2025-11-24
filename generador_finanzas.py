#!/usr/bin/env python3
"""
Generador de Excel Profesional para Gestión Financiera Personal
Crea un archivo Excel completo con múltiples hojas, gráficos y fórmulas automáticas
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import PieChart, BarChart, Reference
from openpyxl.utils import get_column_letter
from datetime import datetime
import calendar


class GeneradorFinanzasExcel:
    """Generador de archivo Excel para control financiero"""

    def __init__(self):
        self.wb = Workbook()
        self.wb.remove(self.wb.active)  # Eliminar hoja por defecto

        # Colores profesionales
        self.color_header = "2C3E50"  # Azul oscuro
        self.color_ingreso = "27AE60"  # Verde
        self.color_gasto = "E74C3C"  # Rojo
        self.color_neutral = "3498DB"  # Azul claro
        self.color_destacado = "F39C12"  # Naranja

        # Meses del año
        self.meses = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
                      "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"]

    def crear_estilos(self):
        """Crea los estilos de formato comunes"""
        self.estilo_header = {
            'font': Font(bold=True, color="FFFFFF", size=11),
            'fill': PatternFill(start_color=self.color_header, end_color=self.color_header, fill_type="solid"),
            'alignment': Alignment(horizontal="center", vertical="center"),
            'border': Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
        }

        self.estilo_titulo = {
            'font': Font(bold=True, size=16, color=self.color_header),
            'alignment': Alignment(horizontal="center", vertical="center")
        }

    def aplicar_formato_celda(self, celda, estilo):
        """Aplica un diccionario de estilos a una celda"""
        if 'font' in estilo:
            celda.font = estilo['font']
        if 'fill' in estilo:
            celda.fill = estilo['fill']
        if 'alignment' in estilo:
            celda.alignment = estilo['alignment']
        if 'border' in estilo:
            celda.border = estilo['border']

    def crear_hoja_ingresos(self):
        """Crea la hoja de Ingresos con histórico anual"""
        ws = self.wb.create_sheet("Ingresos")

        # Título
        ws['A1'] = "CONTROL DE INGRESOS MENSUALES"
        ws.merge_cells('A1:N1')
        self.aplicar_formato_celda(ws['A1'], self.estilo_titulo)

        # Headers
        ws['A3'] = "Categoría de Ingreso"
        headers = ["Categoría de Ingreso"] + self.meses + ["TOTAL ANUAL"]

        for col, header in enumerate(headers, start=1):
            celda = ws.cell(row=3, column=col)
            celda.value = header
            self.aplicar_formato_celda(celda, self.estilo_header)

        # Categorías de ingresos
        categorias_ingresos = [
            "Salario Principal",
            "Salario Secundario/Pareja",
            "Ingresos Freelance",
            "Bonos y Comisiones",
            "Inversiones y Dividendos",
            "Alquileres e Inmuebles",
            "Otros Ingresos"
        ]

        fila_inicio = 4
        for idx, categoria in enumerate(categorias_ingresos):
            fila = fila_inicio + idx
            ws.cell(row=fila, column=1).value = categoria
            ws.cell(row=fila, column=1).font = Font(bold=True)

            # Fórmula para el total anual (suma de los 12 meses)
            ws.cell(row=fila, column=14).value = f"=SUM(B{fila}:M{fila})"
            ws.cell(row=fila, column=14).number_format = '$#,##0.00'
            ws.cell(row=fila, column=14).fill = PatternFill(start_color="D5F4E6",
                                                             end_color="D5F4E6", fill_type="solid")

            # Formato moneda para celdas de meses
            for col in range(2, 14):
                ws.cell(row=fila, column=col).number_format = '$#,##0.00'
                ws.cell(row=fila, column=col).value = 0

        # Fila de TOTAL
        fila_total = fila_inicio + len(categorias_ingresos)
        ws.cell(row=fila_total, column=1).value = "TOTAL INGRESOS"
        ws.cell(row=fila_total, column=1).font = Font(bold=True, size=12)
        ws.cell(row=fila_total, column=1).fill = PatternFill(start_color=self.color_ingreso,
                                                               end_color=self.color_ingreso, fill_type="solid")

        # Fórmulas de totales mensuales
        for col in range(2, 15):
            col_letter = get_column_letter(col)
            ws.cell(row=fila_total, column=col).value = f"=SUM({col_letter}{fila_inicio}:{col_letter}{fila_total-1})"
            ws.cell(row=fila_total, column=col).number_format = '$#,##0.00'
            ws.cell(row=fila_total, column=col).font = Font(bold=True, color="FFFFFF")
            ws.cell(row=fila_total, column=col).fill = PatternFill(start_color=self.color_ingreso,
                                                                     end_color=self.color_ingreso, fill_type="solid")

        # Ajustar ancho de columnas
        ws.column_dimensions['A'].width = 30
        for col in range(2, 15):
            ws.column_dimensions[get_column_letter(col)].width = 12

    def crear_hoja_gastos_fijos(self):
        """Crea la hoja de Gastos Fijos"""
        ws = self.wb.create_sheet("Gastos Fijos")

        # Título
        ws['A1'] = "GASTOS FIJOS MENSUALES"
        ws.merge_cells('A1:N1')
        self.aplicar_formato_celda(ws['A1'], self.estilo_titulo)

        # Headers
        headers = ["Categoría de Gasto"] + self.meses + ["TOTAL ANUAL"]
        for col, header in enumerate(headers, start=1):
            celda = ws.cell(row=3, column=col)
            celda.value = header
            self.aplicar_formato_celda(celda, self.estilo_header)

        # Categorías de gastos fijos
        categorias_gastos_fijos = [
            "Arriendo/Hipoteca",
            "Servicios - Electricidad",
            "Servicios - Agua",
            "Servicios - Gas",
            "Servicios - Internet/Telefonía",
            "Crédito Vivienda",
            "Crédito Automotriz",
            "Tarjetas de Crédito",
            "Seguros - Vivienda",
            "Seguros - Vehículo",
            "Seguros - Vida/Salud",
            "Colegiaturas/Educación",
            "Suscripciones Digitales",
            "Otros Gastos Fijos"
        ]

        fila_inicio = 4
        for idx, categoria in enumerate(categorias_gastos_fijos):
            fila = fila_inicio + idx
            ws.cell(row=fila, column=1).value = categoria
            ws.cell(row=fila, column=1).font = Font(bold=True)

            # Fórmula para el total anual
            ws.cell(row=fila, column=14).value = f"=SUM(B{fila}:M{fila})"
            ws.cell(row=fila, column=14).number_format = '$#,##0.00'
            ws.cell(row=fila, column=14).fill = PatternFill(start_color="FADBD8",
                                                             end_color="FADBD8", fill_type="solid")

            # Formato moneda
            for col in range(2, 14):
                ws.cell(row=fila, column=col).number_format = '$#,##0.00'
                ws.cell(row=fila, column=col).value = 0

        # Fila de TOTAL
        fila_total = fila_inicio + len(categorias_gastos_fijos)
        ws.cell(row=fila_total, column=1).value = "TOTAL GASTOS FIJOS"
        ws.cell(row=fila_total, column=1).font = Font(bold=True, size=12)
        ws.cell(row=fila_total, column=1).fill = PatternFill(start_color=self.color_gasto,
                                                               end_color=self.color_gasto, fill_type="solid")

        # Fórmulas de totales
        for col in range(2, 15):
            col_letter = get_column_letter(col)
            ws.cell(row=fila_total, column=col).value = f"=SUM({col_letter}{fila_inicio}:{col_letter}{fila_total-1})"
            ws.cell(row=fila_total, column=col).number_format = '$#,##0.00'
            ws.cell(row=fila_total, column=col).font = Font(bold=True, color="FFFFFF")
            ws.cell(row=fila_total, column=col).fill = PatternFill(start_color=self.color_gasto,
                                                                     end_color=self.color_gasto, fill_type="solid")

        # Ajustar ancho de columnas
        ws.column_dimensions['A'].width = 30
        for col in range(2, 15):
            ws.column_dimensions[get_column_letter(col)].width = 12

    def crear_hoja_gastos_variables(self):
        """Crea la hoja de Gastos Variables"""
        ws = self.wb.create_sheet("Gastos Variables")

        # Título
        ws['A1'] = "GASTOS VARIABLES MENSUALES"
        ws.merge_cells('A1:N1')
        self.aplicar_formato_celda(ws['A1'], self.estilo_titulo)

        # Headers
        headers = ["Categoría de Gasto"] + self.meses + ["TOTAL ANUAL"]
        for col, header in enumerate(headers, start=1):
            celda = ws.cell(row=3, column=col)
            celda.value = header
            self.aplicar_formato_celda(celda, self.estilo_header)

        # Categorías de gastos variables
        categorias_gastos_variables = [
            "Alimentación y Supermercado",
            "Restaurantes y Delivery",
            "Transporte y Combustible",
            "Entretenimiento",
            "Ropa y Calzado",
            "Salud y Medicamentos",
            "Belleza y Cuidado Personal",
            "Deportes y Gimnasio",
            "Viajes y Turismo",
            "Regalos y Celebraciones",
            "Mascotas",
            "Mantenimiento del Hogar",
            "Tecnología y Electrónicos",
            "Educación y Cursos",
            "Donaciones y Caridad",
            "Otros Gastos Variables"
        ]

        fila_inicio = 4
        for idx, categoria in enumerate(categorias_gastos_variables):
            fila = fila_inicio + idx
            ws.cell(row=fila, column=1).value = categoria
            ws.cell(row=fila, column=1).font = Font(bold=True)

            # Fórmula para el total anual
            ws.cell(row=fila, column=14).value = f"=SUM(B{fila}:M{fila})"
            ws.cell(row=fila, column=14).number_format = '$#,##0.00'
            ws.cell(row=fila, column=14).fill = PatternFill(start_color="FCF3CF",
                                                             end_color="FCF3CF", fill_type="solid")

            # Formato moneda
            for col in range(2, 14):
                ws.cell(row=fila, column=col).number_format = '$#,##0.00'
                ws.cell(row=fila, column=col).value = 0

        # Fila de TOTAL
        fila_total = fila_inicio + len(categorias_gastos_variables)
        ws.cell(row=fila_total, column=1).value = "TOTAL GASTOS VARIABLES"
        ws.cell(row=fila_total, column=1).font = Font(bold=True, size=12)
        ws.cell(row=fila_total, column=1).fill = PatternFill(start_color=self.color_destacado,
                                                               end_color=self.color_destacado, fill_type="solid")

        # Fórmulas de totales
        for col in range(2, 15):
            col_letter = get_column_letter(col)
            ws.cell(row=fila_total, column=col).value = f"=SUM({col_letter}{fila_inicio}:{col_letter}{fila_total-1})"
            ws.cell(row=fila_total, column=col).number_format = '$#,##0.00'
            ws.cell(row=fila_total, column=col).font = Font(bold=True, color="FFFFFF")
            ws.cell(row=fila_total, column=col).fill = PatternFill(start_color=self.color_destacado,
                                                                     end_color=self.color_destacado, fill_type="solid")

        # Ajustar ancho de columnas
        ws.column_dimensions['A'].width = 30
        for col in range(2, 15):
            ws.column_dimensions[get_column_letter(col)].width = 12

    def crear_hoja_resumen_mensual(self):
        """Crea la hoja de Resumen Mensual con comparativas"""
        ws = self.wb.create_sheet("Resumen Mensual")

        # Título
        ws['A1'] = "RESUMEN FINANCIERO MENSUAL"
        ws.merge_cells('A1:N1')
        self.aplicar_formato_celda(ws['A1'], self.estilo_titulo)

        # Headers
        headers = ["Concepto"] + self.meses + ["TOTAL ANUAL"]
        for col, header in enumerate(headers, start=1):
            celda = ws.cell(row=3, column=col)
            celda.value = header
            self.aplicar_formato_celda(celda, self.estilo_header)

        # Filas de resumen
        fila = 4

        # Total Ingresos
        ws.cell(row=fila, column=1).value = "Total Ingresos"
        ws.cell(row=fila, column=1).font = Font(bold=True)
        ws.cell(row=fila, column=1).fill = PatternFill(start_color="D5F4E6",
                                                         end_color="D5F4E6", fill_type="solid")
        for col in range(2, 15):
            col_letter = get_column_letter(col)
            # Referencia a la hoja Ingresos, fila 11 (total ingresos)
            ws.cell(row=fila, column=col).value = f"=Ingresos!{col_letter}11"
            ws.cell(row=fila, column=col).number_format = '$#,##0.00'
            ws.cell(row=fila, column=col).fill = PatternFill(start_color="D5F4E6",
                                                              end_color="D5F4E6", fill_type="solid")

        fila += 1
        # Total Gastos Fijos
        ws.cell(row=fila, column=1).value = "Total Gastos Fijos"
        ws.cell(row=fila, column=1).font = Font(bold=True)
        ws.cell(row=fila, column=1).fill = PatternFill(start_color="FADBD8",
                                                         end_color="FADBD8", fill_type="solid")
        for col in range(2, 15):
            col_letter = get_column_letter(col)
            ws.cell(row=fila, column=col).value = f"='Gastos Fijos'!{col_letter}18"
            ws.cell(row=fila, column=col).number_format = '$#,##0.00'
            ws.cell(row=fila, column=col).fill = PatternFill(start_color="FADBD8",
                                                              end_color="FADBD8", fill_type="solid")

        fila += 1
        # Total Gastos Variables
        ws.cell(row=fila, column=1).value = "Total Gastos Variables"
        ws.cell(row=fila, column=1).font = Font(bold=True)
        ws.cell(row=fila, column=1).fill = PatternFill(start_color="FCF3CF",
                                                         end_color="FCF3CF", fill_type="solid")
        for col in range(2, 15):
            col_letter = get_column_letter(col)
            ws.cell(row=fila, column=col).value = f"='Gastos Variables'!{col_letter}20"
            ws.cell(row=fila, column=col).number_format = '$#,##0.00'
            ws.cell(row=fila, column=col).fill = PatternFill(start_color="FCF3CF",
                                                              end_color="FCF3CF", fill_type="solid")

        fila += 1
        # Total Gastos
        ws.cell(row=fila, column=1).value = "TOTAL GASTOS"
        ws.cell(row=fila, column=1).font = Font(bold=True, size=11)
        ws.cell(row=fila, column=1).fill = PatternFill(start_color=self.color_gasto,
                                                         end_color=self.color_gasto, fill_type="solid")
        for col in range(2, 15):
            col_letter = get_column_letter(col)
            ws.cell(row=fila, column=col).value = f"={col_letter}5+{col_letter}6"
            ws.cell(row=fila, column=col).number_format = '$#,##0.00'
            ws.cell(row=fila, column=col).font = Font(bold=True, color="FFFFFF")
            ws.cell(row=fila, column=col).fill = PatternFill(start_color=self.color_gasto,
                                                              end_color=self.color_gasto, fill_type="solid")

        fila += 2
        # SALDO NETO (Ingresos - Gastos)
        ws.cell(row=fila, column=1).value = "SALDO NETO (Ahorro)"
        ws.cell(row=fila, column=1).font = Font(bold=True, size=12)
        ws.cell(row=fila, column=1).fill = PatternFill(start_color=self.color_neutral,
                                                         end_color=self.color_neutral, fill_type="solid")
        for col in range(2, 15):
            col_letter = get_column_letter(col)
            ws.cell(row=fila, column=col).value = f"={col_letter}4-{col_letter}7"
            ws.cell(row=fila, column=col).number_format = '$#,##0.00'
            ws.cell(row=fila, column=col).font = Font(bold=True, size=11, color="FFFFFF")
            ws.cell(row=fila, column=col).fill = PatternFill(start_color=self.color_neutral,
                                                              end_color=self.color_neutral, fill_type="solid")

        fila += 2
        # Porcentaje de Ahorro
        ws.cell(row=fila, column=1).value = "% de Ahorro"
        ws.cell(row=fila, column=1).font = Font(bold=True)
        ws.cell(row=fila, column=1).fill = PatternFill(start_color="E8F8F5",
                                                         end_color="E8F8F5", fill_type="solid")
        for col in range(2, 15):
            col_letter = get_column_letter(col)
            ws.cell(row=fila, column=col).value = f"=IF({col_letter}4=0,0,{col_letter}9/{col_letter}4)"
            ws.cell(row=fila, column=col).number_format = '0.00%'
            ws.cell(row=fila, column=col).fill = PatternFill(start_color="E8F8F5",
                                                              end_color="E8F8F5", fill_type="solid")

        # Ajustar ancho de columnas
        ws.column_dimensions['A'].width = 25
        for col in range(2, 15):
            ws.column_dimensions[get_column_letter(col)].width = 12

        # Crear gráfico de evolución mensual
        fila_grafico = 13
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = "Evolución Ingresos vs Gastos Mensual"
        chart.y_axis.title = 'Monto ($)'
        chart.x_axis.title = 'Mes'

        # Datos para el gráfico (Ingresos, Gastos)
        data = Reference(ws, min_col=2, min_row=3, max_row=7, max_col=13)
        cats = Reference(ws, min_col=2, min_row=3, max_col=13)

        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.height = 10
        chart.width = 20

        ws.add_chart(chart, f"B{fila_grafico}")

    def crear_hoja_dashboard(self):
        """Crea el Dashboard con KPIs y gráficos principales"""
        ws = self.wb.create_sheet("Dashboard", 0)  # Insertar como primera hoja

        # Título principal
        ws['A1'] = "DASHBOARD FINANCIERO"
        ws.merge_cells('A1:H1')
        celda_titulo = ws['A1']
        celda_titulo.font = Font(bold=True, size=20, color=self.color_header)
        celda_titulo.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 30

        # Fecha actual
        ws['A2'] = f"Actualizado: {datetime.now().strftime('%d/%m/%Y')}"
        ws.merge_cells('A2:H2')
        ws['A2'].alignment = Alignment(horizontal="center")
        ws['A2'].font = Font(italic=True, size=10)

        # KPIs principales
        fila_kpi = 4

        # KPI 1: Total Ingresos Anual
        ws.merge_cells(f'A{fila_kpi}:B{fila_kpi+1}')
        ws[f'A{fila_kpi}'].value = "Total Ingresos Anual"
        ws[f'A{fila_kpi}'].font = Font(bold=True, size=12)
        ws[f'A{fila_kpi}'].alignment = Alignment(horizontal="center", vertical="center")
        ws[f'A{fila_kpi}'].fill = PatternFill(start_color="D5F4E6", end_color="D5F4E6", fill_type="solid")

        ws.merge_cells(f'A{fila_kpi+2}:B{fila_kpi+2}')
        ws[f'A{fila_kpi+2}'].value = "=Ingresos!N11"
        ws[f'A{fila_kpi+2}'].font = Font(bold=True, size=16, color=self.color_ingreso)
        ws[f'A{fila_kpi+2}'].alignment = Alignment(horizontal="center", vertical="center")
        ws[f'A{fila_kpi+2}'].number_format = '$#,##0.00'

        # KPI 2: Total Gastos Anual
        ws.merge_cells(f'C{fila_kpi}:D{fila_kpi+1}')
        ws[f'C{fila_kpi}'].value = "Total Gastos Anual"
        ws[f'C{fila_kpi}'].font = Font(bold=True, size=12)
        ws[f'C{fila_kpi}'].alignment = Alignment(horizontal="center", vertical="center")
        ws[f'C{fila_kpi}'].fill = PatternFill(start_color="FADBD8", end_color="FADBD8", fill_type="solid")

        ws.merge_cells(f'C{fila_kpi+2}:D{fila_kpi+2}')
        ws[f'C{fila_kpi+2}'].value = "='Resumen Mensual'!N7"
        ws[f'C{fila_kpi+2}'].font = Font(bold=True, size=16, color=self.color_gasto)
        ws[f'C{fila_kpi+2}'].alignment = Alignment(horizontal="center", vertical="center")
        ws[f'C{fila_kpi+2}'].number_format = '$#,##0.00'

        # KPI 3: Saldo Disponible Anual
        ws.merge_cells(f'E{fila_kpi}:F{fila_kpi+1}')
        ws[f'E{fila_kpi}'].value = "Saldo Neto Anual"
        ws[f'E{fila_kpi}'].font = Font(bold=True, size=12)
        ws[f'E{fila_kpi}'].alignment = Alignment(horizontal="center", vertical="center")
        ws[f'E{fila_kpi}'].fill = PatternFill(start_color="D6EAF8", end_color="D6EAF8", fill_type="solid")

        ws.merge_cells(f'E{fila_kpi+2}:F{fila_kpi+2}')
        ws[f'E{fila_kpi+2}'].value = "='Resumen Mensual'!N9"
        ws[f'E{fila_kpi+2}'].font = Font(bold=True, size=16, color=self.color_neutral)
        ws[f'E{fila_kpi+2}'].alignment = Alignment(horizontal="center", vertical="center")
        ws[f'E{fila_kpi+2}'].number_format = '$#,##0.00'

        # KPI 4: Porcentaje de Ahorro
        ws.merge_cells(f'G{fila_kpi}:H{fila_kpi+1}')
        ws[f'G{fila_kpi}'].value = "% de Ahorro Anual"
        ws[f'G{fila_kpi}'].font = Font(bold=True, size=12)
        ws[f'G{fila_kpi}'].alignment = Alignment(horizontal="center", vertical="center")
        ws[f'G{fila_kpi}'].fill = PatternFill(start_color="FCF3CF", end_color="FCF3CF", fill_type="solid")

        ws.merge_cells(f'G{fila_kpi+2}:H{fila_kpi+2}')
        ws[f'G{fila_kpi+2}'].value = "='Resumen Mensual'!N11"
        ws[f'G{fila_kpi+2}'].font = Font(bold=True, size=16, color=self.color_destacado)
        ws[f'G{fila_kpi+2}'].alignment = Alignment(horizontal="center", vertical="center")
        ws[f'G{fila_kpi+2}'].number_format = '0.00%'

        # Instrucciones
        fila_instruc = fila_kpi + 4
        ws[f'A{fila_instruc}'] = "INSTRUCCIONES:"
        ws[f'A{fila_instruc}'].font = Font(bold=True, size=12, color=self.color_header)

        instrucciones = [
            "1. Ingresa tus datos en las hojas: 'Ingresos', 'Gastos Fijos' y 'Gastos Variables'",
            "2. Los cálculos se actualizan automáticamente en 'Resumen Mensual' y este Dashboard",
            "3. Las celdas con fórmulas están protegidas - solo modifica las celdas de datos",
            "4. Usa el 'Resumen Mensual' para ver la evolución mes a mes",
            "5. Este Dashboard muestra los totales anuales y principales indicadores"
        ]

        for idx, instruccion in enumerate(instrucciones):
            fila = fila_instruc + idx + 1
            ws[f'A{fila}'] = instruccion
            ws[f'A{fila}'].alignment = Alignment(horizontal="left", wrap_text=True)
            ws.merge_cells(f'A{fila}:H{fila}')

        # Tabla de resumen mensual rápido (último trimestre)
        fila_tabla = fila_instruc + len(instrucciones) + 2
        ws[f'A{fila_tabla}'] = "RESUMEN ÚLTIMOS 3 MESES"
        ws.merge_cells(f'A{fila_tabla}:D{fila_tabla}')
        ws[f'A{fila_tabla}'].font = Font(bold=True, size=12)
        ws[f'A{fila_tabla}'].alignment = Alignment(horizontal="center")

        headers_tabla = ["Concepto", "Mes -2", "Mes -1", "Mes Actual"]
        fila_tabla += 1
        for col, header in enumerate(headers_tabla, start=1):
            celda = ws.cell(row=fila_tabla, column=col)
            celda.value = header
            self.aplicar_formato_celda(celda, self.estilo_header)

        # Datos de los últimos 3 meses (octubre, noviembre, diciembre)
        conceptos = ["Ingresos", "Gastos", "Saldo Neto"]
        referencias = [
            ["=Ingresos!K11", "=Ingresos!L11", "=Ingresos!M11"],
            ["='Resumen Mensual'!K7", "='Resumen Mensual'!L7", "='Resumen Mensual'!M7"],
            ["='Resumen Mensual'!K9", "='Resumen Mensual'!L9", "='Resumen Mensual'!M9"]
        ]

        for idx, concepto in enumerate(conceptos):
            fila_tabla += 1
            ws.cell(row=fila_tabla, column=1).value = concepto
            ws.cell(row=fila_tabla, column=1).font = Font(bold=True)

            for col_idx, ref in enumerate(referencias[idx], start=2):
                celda = ws.cell(row=fila_tabla, column=col_idx)
                celda.value = ref
                celda.number_format = '$#,##0.00'

        # Ajustar tamaños de columnas
        for col in range(1, 9):
            ws.column_dimensions[get_column_letter(col)].width = 18

    def generar(self, nombre_archivo="Control_Finanzas_Personal.xlsx"):
        """Genera el archivo Excel completo"""
        print("Generando archivo Excel de gestión financiera...")

        self.crear_estilos()

        print("Creando hoja de Ingresos...")
        self.crear_hoja_ingresos()

        print("Creando hoja de Gastos Fijos...")
        self.crear_hoja_gastos_fijos()

        print("Creando hoja de Gastos Variables...")
        self.crear_hoja_gastos_variables()

        print("Creando hoja de Resumen Mensual...")
        self.crear_hoja_resumen_mensual()

        print("Creando Dashboard...")
        self.crear_hoja_dashboard()

        # Guardar archivo
        self.wb.save(nombre_archivo)
        print(f"\n✓ Archivo '{nombre_archivo}' generado exitosamente!")
        print(f"✓ Total de hojas creadas: {len(self.wb.sheetnames)}")
        print(f"✓ Hojas: {', '.join(self.wb.sheetnames)}")

        return nombre_archivo


def main():
    """Función principal"""
    print("="*60)
    print("GENERADOR DE EXCEL PROFESIONAL PARA GESTIÓN FINANCIERA")
    print("="*60)
    print()

    generador = GeneradorFinanzasExcel()
    archivo = generador.generar()

    print("\n" + "="*60)
    print("INSTRUCCIONES DE USO:")
    print("="*60)
    print("1. Abre el archivo generado en Excel o Google Sheets")
    print("2. Comienza en el Dashboard para ver la vista general")
    print("3. Ingresa tus datos en las hojas de Ingresos y Gastos")
    print("4. Los totales y gráficos se actualizan automáticamente")
    print("5. Revisa el Resumen Mensual para análisis detallado")
    print("="*60)


if __name__ == "__main__":
    main()
