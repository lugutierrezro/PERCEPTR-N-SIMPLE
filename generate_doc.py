import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
import os

def set_cell_background(cell, color_hex):
    tcPr = cell._element.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    tcPr.append(shd)

def add_code_block(doc, code_text):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = docx.enum.table.WD_TABLE_ALIGNMENT.CENTER
    cell = table.cell(0, 0)
    set_cell_background(cell, "F5F5F5")
    
    tcPr = cell._element.get_or_add_tcPr()
    tcBorders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>'
        f'<w:left w:val="single" w:sz="12" w:space="0" w:color="1B365D"/>' # Borde izquierdo azul oscuro grueso
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(tcBorders)
    
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.15
    
    run = p.add_run(code_text)
    run.font.name = 'Consolas'
    run.font.size = Pt(9.0)
    run.font.color.rgb = RGBColor(0x22, 0x22, 0x22)

def main():
    doc = Document()
    
    # Configurar márgenes
    sections = doc.sections
    for section in sections:
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)
        
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Arial'
    font.size = Pt(11)
    
    # Título Principal
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.space_before = Pt(36)
    title_p.paragraph_format.space_after = Pt(12)
    run_title = title_p.add_run("INFORME TÉCNICO DE LABORATORIO\nPERCEPTRÓN SIMPLE EN APROBACIÓN DE CRÉDITOS")
    run_title.font.name = 'Arial'
    run_title.font.size = Pt(18)
    run_title.font.bold = True
    run_title.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
    
    subtitle_p = doc.add_paragraph()
    subtitle_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle_p.paragraph_format.space_after = Pt(48)
    run_sub = subtitle_p.add_run("Caso de Negocio: Clasificación Automática de Clientes Bancarios")
    run_sub.font.size = Pt(13)
    run_sub.font.italic = True
    run_sub.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
    
    # Datos de portada
    meta_p = doc.add_paragraph()
    meta_p.paragraph_format.space_before = Pt(24)
    meta_p.paragraph_format.space_after = Pt(36)
    run_meta = meta_p.add_run(
        "UNIVERSIDAD CÉSAR VALLEJO\n"
        "CURSO: Sistemas Inteligentes\n"
        "CICLO: VII\n"
        "HERRAMIENTAS: Python 3.12, Pytest, GitHub Actions\n"
        "INTEGRANTE: Desarrollo Asistido por IA\n"
        "FECHA: Julio 2026"
    )
    run_meta.font.size = Pt(10.5)
    run_meta.font.bold = True
    run_meta.font.color.rgb = RGBColor(0x33, 0x33, 0x33)
    
    doc.add_page_break()
    
    # 1. OBJETIVO Y CASO DE NEGOCIO
    h1 = doc.add_paragraph()
    h1_run = h1.add_run("1. OBJETIVO Y CASO DE NEGOCIO")
    h1_run.font.size = Pt(13)
    h1_run.font.bold = True
    h1_run.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
    h1.paragraph_format.space_before = Pt(12)
    h1.paragraph_format.space_after = Pt(6)
    
    doc.add_paragraph(
        "El objetivo principal es implementar desde cero un algoritmo de Perceptrón Simple para resolver "
        "un problema práctico de aprobación de créditos. El banco busca automatizar la aprobación preliminar de créditos "
        "con base en dos variables clave de los clientes: el ingreso mensual e historial crediticio. Mediante esta implementación "
        "se analiza el proceso de aprendizaje de una sola neurona artificial y los límites de su frontera de decisión."
    )
    
    # 2. CÓDIGO FUENTE DEL PROYECTO
    h2 = doc.add_paragraph()
    h2_run = h2.add_run("2. CÓDIGO FUENTE DEL PROYECTO")
    h2_run.font.size = Pt(13)
    h2_run.font.bold = True
    h2_run.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
    h2.paragraph_format.space_before = Pt(18)
    h2.paragraph_format.space_after = Pt(6)
    
    # 2.1 dataset.py
    p = doc.add_paragraph()
    p.add_run("2.1. Dataset de Entrenamiento (src/dataset.py)").font.bold = True
    p.paragraph_format.space_before = Pt(10)
    with open("C:/Users/GUTIERREZ/Documents/S12/Lab3_Perceptron_Simple/src/dataset.py", "r", encoding="utf-8") as f:
        add_code_block(doc, f.read())
        
    # 2.2 perceptron.py
    p = doc.add_paragraph()
    p.add_run("2.2. Implementación de la Neurona (src/perceptron.py)").font.bold = True
    p.paragraph_format.space_before = Pt(10)
    with open("C:/Users/GUTIERREZ/Documents/S12/Lab3_Perceptron_Simple/src/perceptron.py", "r", encoding="utf-8") as f:
        add_code_block(doc, f.read())
        
    # 2.3 main.py
    p = doc.add_paragraph()
    p.add_run("2.3. Script Principal (main.py)").font.bold = True
    p.paragraph_format.space_before = Pt(10)
    with open("C:/Users/GUTIERREZ/Documents/S12/Lab3_Perceptron_Simple/main.py", "r", encoding="utf-8") as f:
        add_code_block(doc, f.read())
        
    # 2.4 test_perceptron.py
    p = doc.add_paragraph()
    p.add_run("2.4. Pruebas Unitarias (tests/test_perceptron.py)").font.bold = True
    p.paragraph_format.space_before = Pt(10)
    with open("C:/Users/GUTIERREZ/Documents/S12/Lab3_Perceptron_Simple/tests/test_perceptron.py", "r", encoding="utf-8") as f:
        add_code_block(doc, f.read())
        
    # 2.5 ci.yml
    p = doc.add_paragraph()
    p.add_run("2.5. Integración Continua (workflows/ci.yml)").font.bold = True
    p.paragraph_format.space_before = Pt(10)
    with open("C:/Users/GUTIERREZ/Documents/S12/Lab3_Perceptron_Simple/.github/workflows/ci.yml", "r", encoding="utf-8") as f:
        add_code_block(doc, f.read())
        
    doc.add_page_break()
    
    # 3. EJECUCIÓN Y PRUEBAS
    h3 = doc.add_paragraph()
    h3_run = h3.add_run("3. EJECUCIÓN Y PRUEBAS LOCALES")
    h3_run.font.size = Pt(13)
    h3_run.font.bold = True
    h3_run.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
    h3.paragraph_format.space_before = Pt(12)
    h3.paragraph_format.space_after = Pt(6)
    
    # Cargar y sanitizar salida del main
    p = doc.add_paragraph()
    p.add_run("3.1. Salida de main.py:").font.bold = True
    main_out = open("C:/Users/GUTIERREZ/Documents/S12/Lab3_Perceptron_Simple/main_output.txt", "r", encoding="utf-16").read()
    main_out_clean = main_out.encode('ascii', 'ignore').decode()
    add_code_block(doc, main_out_clean)
    
    # Cargar y sanitizar salida de tests
    p = doc.add_paragraph()
    p.add_run("3.2. Salida de pytest:").font.bold = True
    p.paragraph_format.space_before = Pt(10)
    test_out = open("C:/Users/GUTIERREZ/Documents/S12/Lab3_Perceptron_Simple/test_output.txt", "r", encoding="utf-16").read()
    test_out_clean = test_out.encode('ascii', 'ignore').decode()
    add_code_block(doc, test_out_clean)
    
    # 4. PREGUNTAS DE ANÁLISIS
    doc.add_page_break()
    h4 = doc.add_paragraph()
    h4_run = h4.add_run("4. CUESTIONARIO DE ANÁLISIS Y RESPUESTAS")
    h4_run.font.size = Pt(13)
    h4_run.font.bold = True
    h4_run.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
    h4.paragraph_format.space_before = Pt(12)
    h4.paragraph_format.space_after = Pt(6)
    
    questions = [
        ("4.1. ¿Qué representan los pesos?", 
         "Los pesos (weights) representan la fuerza sináptica o importancia relativa de cada variable de entrada en "
         "la decisión final de aprobación de crédito. En este caso de estudio, hay dos pesos: w1 asociado al ingreso mensual "
         "del cliente y w2 asociado al historial crediticio. Un peso mayor indica una mayor influencia de esa variable en el "
         "cálculo de la suma ponderada que determinará si el crédito es aprobado o denegado."),
        
        ("4.2. ¿Qué función cumple el bias?", 
         "El bias o sesgo es un parámetro independiente de las entradas de datos que permite mover la línea (hiperplano) "
         "de decisión hacia arriba, abajo, izquierda o derecha en el plano. Matemáticamente, permite que la frontera de decisión "
         "se desplace y no esté forzada a pasar obligatoriamente por el origen (0,0), lo que es crítico para clasificar datos "
         "que no estén centrados en cero."),
        
        ("4.3. ¿Cómo aprende el perceptrón?", 
         "El perceptrón aprende bajo supervisión de forma iterativa a través del error de predicción. Compara su salida calculada "
         "con el valor esperado: error = esperado - predicción. Si la predicción es incorrecta (error != 0), actualiza los pesos "
         "y el bias siguiendo la regla de actualización: w_i = w_i + learning_rate * error * entrada_i, y bias = bias + learning_rate * error. "
         "Esto ajusta los pesos de forma que en la siguiente iteración el modelo se acerque a clasificar correctamente el dato."),
        
        ("4.4. ¿Por qué el perceptrón no puede resolver XOR?", 
         "El perceptrón simple tiene una frontera de decisión estrictamente lineal (una sola línea recta en un plano 2D). "
         "Los datos de la compuerta XOR no son linealmente separables debido a que las clases están ubicadas en posiciones "
         "opuestas (cruzadas). No existe ninguna línea recta que pueda separar los puntos correspondientes a salida 1 de los de salida 0."),
        
        ("4.5. ¿Qué ventajas tiene un perceptrón multicapa?", 
         "El Perceptrón Multicapa (MLP) incorpora capas ocultas con funciones de activación no lineales. Esto le permite trazar "
         "fronteras de decisión no lineales y curvas muy complejas. De acuerdo con el teorema de aproximación universal, un MLP "
         "puede aproximar cualquier función no lineal continua, resolviendo con éxito problemas como XOR, reconocimiento de patrones, "
         "y visión computacional.")
    ]
    
    for q_title, q_ans in questions:
        qp = doc.add_paragraph()
        qp.paragraph_format.space_before = Pt(8)
        qp.paragraph_format.space_after = Pt(2)
        qp.add_run(q_title + "\n").font.bold = True
        qp.add_run(q_ans)
        
    # 5. RETO MIT
    h5 = doc.add_paragraph()
    h5_run = h5.add_run("5. RETO MIT: ANÁLISIS DEL PROBLEMA XOR")
    h5_run.font.size = Pt(13)
    h5_run.font.bold = True
    h5_run.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
    h5.paragraph_format.space_before = Pt(18)
    h5.paragraph_format.space_after = Pt(6)
    
    doc.add_paragraph(
        "El problema de XOR fue la limitación conceptual descrita por Marvin Minsky y Seymour Papert en su libro 'Perceptrons' (1969), "
        "donde demostraron formalmente que una sola neurona lineal no es capaz de representar funciones de no-separabilidad.\n\n"
        "Demostración de la contradicción matemática:\n"
        "Para una neurona con entradas x1 y x2, pesos w1 y w2 y sesgo b, con función escalón (salida 1 si sum >= 0, sino 0):\n"
        "1. Para (0,0) -> Salida = 0: b < 0\n"
        "2. Para (0,1) -> Salida = 1: w2 + b >= 0\n"
        "3. Para (1,0) -> Salida = 1: w1 + b >= 0\n"
        "4. Para (1,1) -> Salida = 0: w1 + w2 + b < 0\n\n"
        "Si sumamos las ecuaciones (2) y (3), obtenemos:\n"
        "   w1 + w2 + 2b >= 0\n"
        "Si reescribimos la ecuación (4) sumándole 'b' a ambos lados, sabiendo que b < 0 por (1), resulta:\n"
        "   w1 + w2 + 2b < b < 0  =>  w1 + w2 + 2b < 0\n\n"
        "Esto genera una contradicción directa: la suma w1 + w2 + 2b debe ser mayor o igual a 0 y menor que 0 al mismo tiempo. "
        "Por lo tanto, no existe solución analítica para un perceptrón simple.\n\n"
        "Propuesta del Perceptrón Multicapa:\n"
        "El MLP resuelve esto transformando el espacio bidimensional de entrada a un nuevo espacio geométrico intermedio a través "
        "de neuronas en la capa oculta. Por ejemplo, utilizando dos neuronas ocultas, una puede comportarse como AND y otra como OR, "
        "para que la neurona de salida combine sus outputs mediante una compuerta intermedia. Al usar funciones no lineales continuas "
        "como la Sigmoide, las neuronas se combinan de tal forma que la red de dos capas puede doblar la superficie de decisión y "
        "separar perfectamente las salidas de XOR con error cero, como se demostró en el Laboratorio 2."
    )
    
    doc.save("C:/Users/GUTIERREZ/Documents/S12/Lab3_Perceptron_Simple/Reporte_Lab_Perceptron_Simple_UCV.docx")
    print("Reporte de UCV Perceptron generado exitosamente.")

if __name__ == "__main__":
    main()
