import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# --- DATOS DEL PLAN DE ENTRENAMIENTO (Mantenidos) ---
plan_data = [
    # Fase 1 (Adaptada) - Aumento de volumen base
    ["1", "Desc", "CF 6km", "Ejercicio Core", "CF 7km", "Desc", "TL 12km", "CF 5km (Opc)", "[~30 km]", "Inicio suave, ritmo fácil"], # Core a Mie
    ["2", "Desc", "CF 7km", "Ejercicio Core", "CF 8km", "Desc", "TL 14km", "CF 5km (Opc)", "[~34 km]", "Aumento gradual"], # Core a Mie
    ["3", "Desc", "CF 7km", "Ejercicio Core", "CF 8km", "Desc", "TL 15km", "Desc", "[~36 km]", "Añadir 4º día si va bien"], # Core a Mie
    ["4", "Desc", "CF 8km", "Ejercicio Core", "CF 8km", "Desc", "TL 15km", "CF 6km (Opc)", "[~37 km]", "**Semana de Descarga**"], # Core a Mie
    # Fase 2 (Adaptada) - Intro Strides, mayor volumen
    ["5", "Desc", "CF 10km+Std", "Ejercicio Core", "CF 10km", "Desc", "TL 20km", "Desc", "[~49 km]", "Introducir Strides (4-6)"], # Core a Mie (Según lógica original para esta semana)
    ["6", "Desc", "CF 10km+Std", "Ejercicio Core", "CF 12km", "Desc", "TL 22km", "CF 7km (Opc)", "[~61 km]", "Aumento de TL"], # Core a Mie (Según lógica original para esta semana)
    ["7", "Desc", "CF 10km+Std", "Ejercicio Core", "CF 12km", "Desc", "TL 24km", "Desc", "[~56 km]", "Adaptando volumen"], # Core a JUEVES aquí (Col 5) según lógica original!
    ["8", "Desc", "CF 9km+Std", "Ejercicio Core", "CF 10km", "Desc", "TL 18km", "CF 7km (Opc)", "[~52 km]", "**Semana de Descarga**"], # Core a Mie
    # Fase 3a (Adaptada) - Intro RC más largos
    ["9", "Desc", "RC: 10k total (6k RC)", "CF 10km", "CF 12km+Std", "Ejercicio Core", "TL 25km", "CF 8km (Opc)", "[~65 km]", "Primera sesión RC más larga"], # Core a VIERNES aquí (Col 6) según lógica original!
    ["10", "Desc", "CF 10km+Std", "Ejercicio Core", "RC: 12k total (7k RC)", "Desc", "TL 26km", "Desc", "[~60 km]", "Incremento RC"], # Core a Mie
    ["11", "Desc", "CF 11km+Std", "CF 12km", "CF 10km", "Ejercicio Core", "TL 28km", "CF 8km (Opc)", "[~69 km]", "Aumento de TL"], # Core a VIERNES aquí (Col 6)
    ["12", "Desc", "CF 10km", "Ejercicio Core", "RC: 9k total (5k RC)", "Desc", "TL 20km", "Desc", "[~39 km]", "**Semana de Descarga** (TL y RC reducidos)"], # Core a Mie
    # Fase 3b (Adaptada) - Consolidación RC y TL
    ["13", "Desc", "RC: 12k total (8k RC)", "CF 12km", "CF 10km+Std", "Ejercicio Core", "TL 28km", "CF 8km (Opc)", "[~70 km]", "Aumenta duración RC"], # Core a VIERNES aquí (Col 6)
    ["14", "Desc", "CF 11km+Std", "Ejercicio Core", "RC: 12k total (8k RC)", "Desc", "TL 30km", "Desc", "[~65 km]", "TL consistente"], # Core a Mie
    ["15", "Desc", "CF 12km+Std", "CF 12km", "CF 10km", "Ejercicio Core", "TL 32km", "CF 8km (Opc)", "[~74 km]", "TL más larga hasta ahora"], # Core a VIERNES aquí (Col 6)
    ["16", "Desc", "CF 10km", "Ejercicio Core", "RC: 10k total (6k RC)", "Desc", "TL 22km", "Desc", "[~42 km]", "**Semana de Descarga**"], # Core a Mie
    # Fase 4 (Adaptada) - Intro RM, TL con RM, Pico
    ["17", "Desc", "Bloques RM: 14k total (3x3km RM)", "CF 12km", "CF 10km+Std", "Ejercicio Core", "TL 32km (8-10k RM incl.)", "CF 8km (Opc)", "[~84 km]", "Primera TL con RM. ¡Nutrición!"], # Core a VIERNES aquí (Col 6)
    ["18", "Desc", "RC: 12k total (8k RC)", "Ejercicio Core", "CF 10km+Std", "Desc", "TL 35km (15k RM incl.)", "Desc", "[~84 km]", "Bloque RM largo en TL"], # Core a Mie
    ["19", "Desc", "Bloques RM: 15k total (3x4km RM)", "CF 12km", "CF 10km", "Ejercicio Core", "TL 36-38km (18-20k RM incl.)", "CF 8km (Opc)", "[~90-95 km]", "**Semana PICO. ¡TL más larga!**"], # Core a VIERNES aquí (Col 6)
    ["20", "Desc", "RC: 10k total (6k RC)", "Ejercicio Core", "CF 10km+Std", "Desc", "TL 25km (fácil)", "Desc", "[~63 km]", "Empezar a reducir volumen"], # Core a Mie
    # Taper (Adaptado)
    ["21", "Desc", "Bloques RM: 10k total (2x2km RM)", "CF 10km", "CF 8km", "Ejercicio Core", "TL 20km (fácil)", "Desc", "[~56 km]", "**Inicio Taper Formal**"], # Core a VIERNES aquí (Col 6)
    ["22", "Desc", "CF 8km + 4-6 Strides", "Ejercicio Core", "CF 8km", "Desc", "TL 15km (fácil)", "Desc", "[~46 km]", "Reducción Taper"], # Core a Mie
    ["23", "Desc", "CF 6km + 4x400m (R5k/10k)", "Desc", "CF 6km", "Desc", "TL 10km (fácil)", "Desc", "[~28 km + 400s]", "Última TL corta, chispa"], # Core a LUNES aquí (Col 2) según lógica original!
    ["24", "Desc", "**CF 5km + 3-4 Strides**", "Desc", "**CF 3-4km (muy suave)**", "**Descanso**", "**Descanso Total**", "**¡¡MARATÓN (OBJ: 4:00/km)!!**", "[~8-9 km]", "Semana Carrera. Descansar!"] # Core a LUNES aquí (Col 2)
]


# --- DEFINICIÓN DE COLORES Y LEYENDA (Adaptados para impresión, sin FC) ---
color_map = {
    "DESC": "FFFFCC",  # Amarillo pálido (Descanso) -> OK para impresión
    "CF": "DDEBF7",    # Azul claro (Carrera Fácil) -> OK para impresión
    "TL": "C6E0B4",    # Verde claro (Tirada Larga) -> OK para impresión
    "RC": "FCE4D6",    # Naranja claro (Ritmo Controlado) -> OK para impresión
    "RM": "F8CBAD",    # Naranja más oscuro (Ritmo Maratón) -> OK para impresión
    "STRIDES": "D9E1F2", # Azul grisáceo claro (+Std / Strides) -> OK para impresión
    "CORE_DETAIL": "C6E0B4", # Verde claro (para Ejercicio Core detallado) -> OK para impresión
    "400M": "F4B084",  # Naranja/Rojo claro (Series 400m) -> OK para impresión
    "MARATÓN": "FF0000", # Rojo brillante -> OK para impresión (texto será negro)
    "DESCARGA_NOTE": "D9D9D9", # Gris claro (para fondo de notas especiales) -> OK para impresión
    "HEADER": "BFBFBF", # Gris medio para cabeceras -> OK para impresión
    "WEEK_COL": "F2F2F2", # Gris muy claro para columna semana -> OK para impresión
    # "FC_NOTE" ha sido eliminado
}

# --- LEYENDA SIN INFO DE FC ---
legend_info = {
    "CF": ("Carrera Fácil (Ritmo 6:00-6:45/km o más lento). Ritmo conversacional cómodo.", "CF"),
    "TL": ("Tirada Larga (Normalmente a ritmo CF, salvo indicación específica). Puede incluir bloques a otros ritmos.", "TL"),
    "RC": ("Ritmo Controlado/Tempo (Ritmo ~5:15-5:35/km). Sensación 'cómodamente dura'.", "RC"),
    "RM": ("Ritmo Maratón (Ritmo ~5:40-6:00/km). Esfuerzo objetivo para la carrera, debe sentirse sostenible.", "RM"),
    "+Std / Stride": ("Incluye Strides (Aceleraciones cortas, de 80-100m, progresivas y controladas al final de la carrera).", "STRIDES"),
    "Ejercicio Core": ("Rutina de Fortalecimiento del Core / Cross-Training / Fuerza.", "CORE_DETAIL"),
    "Desc": ("Descanso / Día Libre / Descanso Activo (ej. caminata suave).", "DESC"),
    "400m": ("Series Cortas (ej. a Ritmo ~10k/5k). Esfuerzo alto en intervalos cortos.", "400M"),
    "Descarga": ("Semana de Volumen/Intensidad Reducida para recuperación y asimilación.", "DESCARGA_NOTE"),
    "Maratón": ("¡Día de la Carrera!", "MARATÓN"),
}


# --- RUTINAS DE CORE (Mantenidas exactamente igual) ---
core_routine_fase1 = """Fase 1 (Sem 1-4) - 2 Series:
- Puente Glúteo: 2x12 reps
- Pájaro-Perro: 2x10 reps/lado
- Plancha Frontal: 2x30 seg
- Plancha Lateral: 2x20 seg/lado
- Sentadillas (PC): 2x10-12 reps
- Zancadas (Alt.): 2x8-10 reps/pierna
- Elev. Lat. Pierna: 2x12 reps/lado
(Opc: Monster Walk 2x10-12 pasos/lado)"""
core_routine_fase2 = """Fase 2 (Sem 5-8) - 3 Series:
- Puente Glúteo: 3x15-18 reps          # 3 series, más reps
- Pájaro-Perro/Bicho Muerto: 3x12-15 reps/lado # 3 series, más reps
- Plancha Frontal: 3x45-50 seg         # 3 series, más duración
- Plancha Lateral: 3x30-40 seg/lado   # 3 series, más duración
- Sentadillas (PC): 3x15-18 reps       # 3 series, más reps
- Zancadas (Alt.): 3x10-12 reps/pierna # 3 series, más reps
- Peso Muerto Rumano (PC/ligero): 3x15 reps # 3 series, más reps
- Elev. Lat. Pierna: 3x15-18 reps/lado # 3 series, más reps
(Opc: Monster Walk 3x12-15 pasos/lado)""" # 3 series
core_routine_fase3a = """Fase 3a (Sem 9-12) - 3 Series:
- Puente Glúteo: 3x18-20 reps          # Más reps
- Pájaro-Perro/Bicho Muerto: 3x15-18 reps/lado # Más reps
- Plancha Frontal: 3x50-60 seg         # Más duración
- Plancha Lateral: 3x40-45 seg/lado   # Más duración
- Sentadillas (PC/+ligero): 3x18-20 reps # Más reps
- Zancadas (Alt.): 3x12 reps/pierna    # Más reps
- Peso Muerto Rumano (+ligero): 3x15-18 reps # Más reps
- Elev. Lat. Pierna: 3x18-20 reps/lado # Más reps
(Opc: Step-Ups 3x10-12 reps/pierna)""" # Aumento ligero reps
core_routine_fase3b = """Fase 3b (Sem 13-16) - 3 Series:
- Puente Glúteo: 3x18-20 reps          # Mantiene alto
- Pájaro-Perro/Bicho Muerto: 3x15-18 reps/lado # Mantiene alto
- Plancha Frontal: 3x60 seg            # Consolidar 1 min
- Plancha Lateral: 3x45 seg/lado      # Consolidar 45s
- Sentadillas (PC/+ligero): 3x18-20 reps # Mantiene alto
- Zancadas (Alt.): 3x12 reps/pierna    # Mantiene alto
- Peso Muerto Rumano (+ligero): 3x15-18 reps # Mantiene alto
- Elev. Lat. Pierna: 3x18-20 reps/lado # Mantiene alto
(Opc: Step-Ups 3x12 reps/pierna)""" # Ligeramente más reps
core_routine_fase4 = """Fase 4 (Sem 17-20) - 3 Series (Mantenimiento, priorizar carrera):
- Puente Glúteo: 3x15-18 reps          # Ligera reducción vs Fase 3b
- Pájaro-Perro/Bicho Muerto: 3x12-15 reps/lado # Ligera reducción vs Fase 3b
- Plancha Frontal: 3x50-60 seg         # Mantener duración
- Plancha Lateral: 3x40-45 seg/lado   # Mantener duración
- Sentadillas: 3x15-18 reps            # Ligera reducción vs Fase 3b
- Zancadas: 3x10-12 reps/pierna        # Ligera reducción vs Fase 3b
- Peso Muerto Rumano: 3x12-15 reps     # Ligera reducción vs Fase 3b
- Elev. Lat. Pierna: 3x15-18 reps/lado # Ligera reducción vs Fase 3b
(Opc: Step-Ups 3x10-12 reps/pierna) # Mantener
(Nota: No fatigarse en exceso, ajustar si es necesario)"""
core_routine_fase5 = """Fase 5 Taper (Sem 21) - 2 Series (Reducción notable):
- Puente Glúteo: 2x12-15 reps          # Baja a 2 series, reps moderadas
- Pájaro-Perro/Bicho Muerto: 2x10-12 reps/lado
- Plancha Frontal: 2x30-40 seg
- Plancha Lateral: 2x25-30 seg/lado
- Sentadillas (PC): 2x12-15 reps
- Zancadas (Alt.): 2x8-10 reps/pierna
- Peso Muerto Rumano (PC/muy ligero): 2x10-12 reps
- Elev. Lat. Pierna: 2x12-15 reps/lado"""
core_routine_fase6 = """Fase 6 Taper (Sem 22) - 1-2 Series (Muy ligero, activación):
- Puente Glúteo: 1-2x12 reps           # Baja series/reps
- Pájaro-Perro/Bicho Muerto: 1-2x10 reps/lado
- Plancha Frontal: 1-2x30 seg
- Plancha Lateral: 1-2x20-25 seg/lado
- Sentadillas (PC): 1-2x10-12 reps (activación)
- Peso Muerto Rumano (PC): 1-2x10 reps
- Elev. Lat. Pierna: 1-2x10-12 reps/lado"""
core_routine_fase7 = """Fase 7 Taper (Sem 23) - 1 Serie (Activación mínima):
- Puente Glúteo: 1x10-12 reps
- Pájaro-Perro: 1x8-10 reps/lado
- Plancha Frontal: 1x20-30 seg (opc)
- Peso Muerto Rumano (PC): 1x8-10 reps (opc)
- Elev. Lat. Pierna: 1x10 reps/lado (opc)"""
core_routine_fase8 = """Fase 8 Maratón (Sem 24) - 1 Serie (Opcional MUY Ligero):
- Puente Glúteo: 1x8-10 reps (suave)
- Pájaro-Perro: 1x6-8 reps/lado (suave)
(Sólo si te hace sentir bien, si no, DESCANSAR)"""

# --- FUNCIÓN PARA OBTENER RUTINA DE CORE (Mantenida) ---
def get_core_routine(week):
    if 1 <= week <= 4: return core_routine_fase1
    elif 5 <= week <= 8: return core_routine_fase2
    elif 9 <= week <= 12: return core_routine_fase3a
    elif 13 <= week <= 16: return core_routine_fase3b
    elif 17 <= week <= 20: return core_routine_fase4
    elif week == 21: return core_routine_fase5
    elif week == 22: return core_routine_fase6
    elif week == 23: return core_routine_fase7
    elif week == 24: return core_routine_fase8
    else: return "Rutina Core No Definida"

# --- MAPEO DÍAS DE CORE (Mantenido) ---
core_days_schedule = {
    (1, 4), (2, 4), (3, 4), (4, 4),
    (5, 4), (6, 4), (7, 5), (8, 4),
    (9, 6), (10, 4), (11, 6), (12, 4),
    (13, 6), (14, 4), (15, 6), (16, 4),
    (17, 6), (18, 4), (19, 6), (20, 4),
    (21, 6), (22, 4), (23, 2), (24, 2)
}


# --- CREACIÓN DEL ARCHIVO EXCEL ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Plan Maraton Imprimible" # Título de hoja actualizado

# --- INSERTAR LEYENDA ---
legend_start_row = 1
ws.merge_cells(start_row=legend_start_row, start_column=1, end_row=legend_start_row, end_column=3)
title_cell = ws.cell(row=legend_start_row, column=1, value="LEYENDA DE TÉRMINOS Y COLORES") # Título simplificado
title_cell.font = Font(bold=True, size=14)
title_cell.alignment = Alignment(horizontal='center')

# --- CONTINUACIÓN DE LA LEYENDA (Sin nota FC) ---
# current_row = fc_note_row + 2 # <-- Línea original eliminada
current_row = legend_start_row + 1 # Empezar la leyenda justo debajo del título
legend_col_term = 1
legend_col_desc = 2
ws.column_dimensions[get_column_letter(legend_col_term)].width = 18
ws.column_dimensions[get_column_letter(legend_col_desc)].width = 60 # Ancho mantenido

thin_border = Border(left=Side(style='thin'),
                     right=Side(style='thin'),
                     top=Side(style='thin'),
                     bottom=Side(style='thin'))

# Ordenar leyenda para claridad (opcional, usa el orden del diccionario)
legend_items_ordered = list(legend_info.items())

for term, (description, color_key) in legend_items_ordered:
    term_cell = ws.cell(row=current_row, column=legend_col_term, value=term)
    desc_cell = ws.cell(row=current_row, column=legend_col_desc, value=description)

    term_cell.font = Font(bold=True) # Texto negro por defecto
    term_cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    desc_cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    term_cell.border = thin_border
    desc_cell.border = thin_border

    # Asegurarse de que la clave de color existe antes de usarla
    if color_key and color_key in color_map:
        hex_color = color_map[color_key]
        fill = PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")
        term_cell.fill = fill
        # NO aplicar texto blanco, excepto si se decide específicamente para un color
        # if color_key == "MARATÓN": # --> Ya no se necesita texto blanco
        #    term_cell.font = Font(bold=True, color="FFFFFF") # <-- Eliminado

    elif color_key == "DESCARGA_NOTE": # Aplicar color gris a la celda de descripción también
         fill_desc = PatternFill(start_color=color_map["DESCARGA_NOTE"], end_color=color_map["DESCARGA_NOTE"], fill_type="solid")
         term_cell.fill = fill_desc # Término también gris
         desc_cell.fill = fill_desc

    current_row += 1


# --- INSERTAR PLAN DE ENTRENAMIENTO ---
plan_start_row = current_row + 1 # Ajustar fila de inicio del plan

# --- CABECERAS Y DATOS DEL PLAN (El resto del código se mantiene igual, excepto formato Maratón) ---

# 2. Añadir Cabeceras
headers = ["Semana", "Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo", "Total Semanal", "Notas"]
header_fill = PatternFill(start_color=color_map["HEADER"], end_color=color_map["HEADER"], fill_type="solid")
for col_num, header in enumerate(headers, 1):
    cell = ws.cell(row=plan_start_row, column=col_num)
    cell.value = header
    cell.font = Font(bold=True) # Texto negro por defecto
    cell.alignment = Alignment(horizontal='center', vertical='center')
    cell.fill = header_fill
    cell.border = thin_border

# 3. Añadir los datos del plan y aplicar formato
data_row_start = plan_start_row + 1
for row_idx, week_data in enumerate(plan_data):
    current_excel_row = data_row_start + row_idx
    week_str = str(week_data[0]) if week_data and len(week_data) > 0 else None
    try:
        week_num = int(week_str) if week_str else -1
    except (ValueError, TypeError):
        week_num = -1 # Marcar como inválido

    if len(week_data) < len(headers):
         week_data.extend([""] * (len(headers) - len(week_data)))

    # Determinar la columna del día de core para esta semana específica
    core_detail_col = None
    for week, col in core_days_schedule:
        if week == week_num:
            core_detail_col = col
            break # Encontrado el día de core para esta semana

    for col_idx, original_value in enumerate(week_data):
        col_num = col_idx + 1
        cell = ws.cell(row=current_excel_row, column=col_num)
        cell_text_original = str(original_value) if original_value is not None else ""
        cell_text_upper = cell_text_original.upper()

        # --- Lógica Principal de Formato ---
        if col_num == core_detail_col: # Es la columna designada para core detallado ESTA SEMANA
            core_routine = get_core_routine(week_num)
            cell.value = core_routine
            cell.fill = PatternFill(start_color=color_map["CORE_DETAIL"], end_color=color_map["CORE_DETAIL"], fill_type="solid")
            cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
            cell.font = Font(size=8) # Texto negro por defecto
            cell.border = thin_border
        else:
            # --- Celda Normal (Sin core detallado) ---
            cell.value = cell_text_original
            cell.border = thin_border
            cell.font = Font() # Asegurar fuente por defecto (negra)

            # Aplicar formato según COLUMNA y CONTENIDO ORIGINAL para color
            if col_num == 1: # Columna Semana
                cell.fill = PatternFill(start_color=color_map["WEEK_COL"], end_color=color_map["WEEK_COL"], fill_type="solid")
                cell.alignment = Alignment(horizontal='center', vertical='center')
            elif 2 <= col_num <= 8: # Columnas Lunes a Domingo
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                found_color = False

                if "MARATÓN" in cell_text_upper:
                     fill = PatternFill(start_color=color_map["MARATÓN"], end_color=color_map["MARATÓN"], fill_type="solid")
                     cell.fill = fill
                     # Asegurar texto NEGRO y negrita para MARATÓN
                     cell.font = Font(bold=True, color="000000")
                     found_color = True
                elif "RM" in cell_text_upper:
                     fill = PatternFill(start_color=color_map["RM"], end_color=color_map["RM"], fill_type="solid")
                     cell.fill = fill; found_color = True
                elif "RC" in cell_text_upper:
                     fill = PatternFill(start_color=color_map["RC"], end_color=color_map["RC"], fill_type="solid")
                     cell.fill = fill; found_color = True
                elif "400M" in cell_text_upper:
                     fill = PatternFill(start_color=color_map["400M"], end_color=color_map["400M"], fill_type="solid")
                     cell.fill = fill; found_color = True
                elif "TL" in cell_text_upper:
                     fill = PatternFill(start_color=color_map["TL"], end_color=color_map["TL"], fill_type="solid")
                     cell.fill = fill; found_color = True
                elif "+STD" in cell_text_upper or "STRIDES" in cell_text_upper:
                     fill = PatternFill(start_color=color_map["STRIDES"], end_color=color_map["STRIDES"], fill_type="solid")
                     cell.fill = fill; found_color = True
                elif "CF" in cell_text_upper:
                     fill = PatternFill(start_color=color_map["CF"], end_color=color_map["CF"], fill_type="solid")
                     cell.fill = fill; found_color = True
                elif "EJERCICIO CORE" in cell_text_upper and not found_color:
                      fill = PatternFill(start_color=color_map["CORE_DETAIL"], end_color=color_map["CORE_DETAIL"], fill_type="solid")
                      cell.fill = fill; found_color = True
                      cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                elif "DESC" in cell_text_upper and not found_color:
                     fill = PatternFill(start_color=color_map["DESC"], end_color=color_map["DESC"], fill_type="solid")
                     cell.fill = fill; found_color = True

                # Aplicar negrita si hay '**' y no es Maratón (que ya tiene su propia negrita)
                if "**" in cell_text_original and not ("MARATÓN" in cell_text_upper):
                     # Asegurar que no sobrescribimos la fuente específica de Maratón
                     current_font = cell.font
                     cell.font = Font(bold=True,
                                       size=current_font.size,
                                       italic=current_font.italic,
                                       color=current_font.color if current_font.color else "000000") # Mantener color si ya se asignó


            elif col_num == 9: # Columna Total Semanal
                cell.alignment = Alignment(horizontal='center', vertical='center')
            elif col_num == 10: # Columna Notas
                notes_text = str(original_value).upper() if original_value else ""
                cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
                is_special_note = "DESCARGA" in notes_text or "PICO" in notes_text or "TAPER" in notes_text
                if is_special_note:
                    cell.fill = PatternFill(start_color=color_map["DESCARGA_NOTE"], end_color=color_map["DESCARGA_NOTE"], fill_type="solid")
                is_bold_note = "**" in str(original_value)
                cell.font = Font(bold=is_bold_note or is_special_note) # Texto negro por defecto


# 5. Ajustar Ancho de Columnas y Alto de Filas (mantenido)
plan_col_widths = {'A': 8, 'B': 20, 'C': 20, 'D': 40, 'E': 20, 'F': 20, 'G': 20, 'H': 20, 'I': 15, 'J': 45}
for col_letter_plan, width_plan in plan_col_widths.items():
     ws.column_dimensions[col_letter_plan].width = width_plan

# Ajustar altura de fila para días con core detallado (mantenido)
for row_num in range(data_row_start, ws.max_row + 1):
     cell_check = ws.cell(row=row_num, column=1).value
     is_core_week = False
     if cell_check is not None:
         try:
            week_num_check = int(cell_check)
            for week, col in core_days_schedule:
                 if week == week_num_check:
                      is_core_week = True
                      break
            if is_core_week:
                 ws.row_dimensions[row_num].height = 115
         except (ValueError, TypeError):
             continue # Si no es un número de semana, seguir

# 6. Guardar el archivo
file_name = "plan_maraton_imprimible.xlsx" # Nombre de archivo actualizado
try:
    wb.save(file_name)
    print(f"¡Archivo '{file_name}' creado con éxito!")
    print("Se ha eliminado la información de Frecuencia Cardíaca y ajustado los colores para impresión.")
except PermissionError:
    print(f"Error: Permiso denegado. Asegúrate de que el archivo '{file_name}' no esté abierto.")
    print("Por favor, cierra el archivo Excel y ejecuta el script de nuevo.")
except Exception as e:
    print(f"Ocurrió un error inesperado al guardar el archivo: {e}")