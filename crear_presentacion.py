#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
import requests
from io import BytesIO
from PIL import Image

def descargar_imagen(url):
    """Descarga una imagen desde una URL"""
    try:
        response = requests.get(url, timeout=10)
        return BytesIO(response.content)
    except:
        return None

def agregar_titulo_diapositiva(slide, titulo, subtitulo=None):
    """Agrega título a una diapositiva"""
    title = slide.shapes.title
    title.text = titulo
    title.text_frame.paragraphs[0].font.size = Pt(32)
    title.text_frame.paragraphs[0].font.bold = True
    title.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    if subtitulo and len(slide.placeholders) > 1:
        subtitle = slide.placeholders[1]
        subtitle.text = subtitulo
        subtitle.text_frame.paragraphs[0].font.size = Pt(20)

def agregar_contenido_texto(slide, contenido_lista, left=1, top=2, width=8, height=4):
    """Agrega contenido de texto en viñetas"""
    textbox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    text_frame = textbox.text_frame
    text_frame.word_wrap = True
    
    for i, item in enumerate(contenido_lista):
        if i == 0:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
        p.text = item
        p.level = 0
        p.font.size = Pt(16)
        p.space_before = Pt(6)

def agregar_imagen_url(slide, url, left, top, width, height):
    """Agrega una imagen desde URL a la diapositiva"""
    img_stream = descargar_imagen(url)
    if img_stream:
        try:
            slide.shapes.add_picture(img_stream, Inches(left), Inches(top), 
                                    width=Inches(width), height=Inches(height))
            return True
        except:
            return False
    return False

# Crear presentación
prs = Presentation()
prs.slide_width = Inches(10)
prs.slide_height = Inches(7.5)

# Diapositiva 1: Portada
slide = prs.slides.add_slide(prs.slide_layouts[6])  # Layout en blanco
# Fondo azul
background = slide.shapes.add_shape(1, 0, 0, prs.slide_width, prs.slide_height)
background.fill.solid()
background.fill.fore_color.rgb = RGBColor(0, 51, 102)

# Título principal
title_box = slide.shapes.add_textbox(Inches(0.5), Inches(2), Inches(9), Inches(2))
title_frame = title_box.text_frame
title_frame.word_wrap = True
p = title_frame.paragraphs[0]
p.text = "Evaluación de Bolos Intraruminales para el Monitoreo de Variables Fisiológicas en Vacas Lecheras"
p.font.size = Pt(36)
p.font.bold = True
p.font.color.rgb = RGBColor(255, 255, 255)
p.alignment = PP_ALIGN.CENTER

# Subtítulo
subtitle_box = slide.shapes.add_textbox(Inches(0.5), Inches(4.5), Inches(9), Inches(1))
subtitle_frame = subtitle_box.text_frame
p2 = subtitle_frame.paragraphs[0]
p2.text = "Bos taurus x Bos indicus en el Trópico Húmedo"
p2.font.size = Pt(24)
p2.font.color.rgb = RGBColor(255, 255, 255)
p2.alignment = PP_ALIGN.CENTER

# Autores
author_box = slide.shapes.add_textbox(Inches(0.5), Inches(6), Inches(9), Inches(1))
author_frame = author_box.text_frame
p3 = author_frame.paragraphs[0]
p3.text = "Juan Diego Quiroa Contreras | Juan Carlos Villeda Guerra\nUniversidad EARTH - 2025"
p3.font.size = Pt(16)
p3.font.color.rgb = RGBColor(255, 255, 255)
p3.alignment = PP_ALIGN.CENTER

# Diapositiva 2: Contexto - Cambio Climático
slide = prs.slides.add_slide(prs.slide_layouts[1])
agregar_titulo_diapositiva(slide, "Contexto: Cambio Climático y Ganadería")
contenido = [
    "• El cambio climático afecta drásticamente la producción ganadera",
    "• Aumento de temperatura global desde finales del siglo XIX",
    "• Alteraciones en patrones de lluvia y niveles de CO₂",
    "• Impacto directo e indirecto en la salud animal",
    "• Estrés térmico: principal desafío en el trópico húmedo"
]
agregar_contenido_texto(slide, contenido)

# Diapositiva 3: Importancia de la Ganadería en Costa Rica
slide = prs.slides.add_slide(prs.slide_layouts[1])
agregar_titulo_diapositiva(slide, "Ganadería en Costa Rica")
contenido = [
    "• Hato ganadero nacional: 1,621,727 cabezas (2021)",
    "• Ganado lechero: 16.2% del total (262,632 cabezas)",
    "• Representa 16.2% del valor agregado del sector agropecuario",
    "• Actividad económica fundamental para el país",
    "• Necesidad de optimizar producción y bienestar animal"
]
agregar_contenido_texto(slide, contenido)

# Diapositiva 4: Problemática - Estrés Térmico
slide = prs.slides.add_slide(prs.slide_layouts[1])
agregar_titulo_diapositiva(slide, "Problemática: Estrés Térmico")
contenido = [
    "• Afecta funciones metabólicas y digestivas",
    "• Reduce ingesta de forrajes",
    "• Disminuye eficiencia de conversión alimenticia",
    "• Impacta negativamente la producción de leche",
    "• Aumenta susceptibilidad a enfermedades metabólicas"
]
agregar_contenido_texto(slide, contenido)

# Diapositiva 5: Acidosis Ruminal
slide = prs.slides.add_slide(prs.slide_layouts[1])
agregar_titulo_diapositiva(slide, "Acidosis Ruminal: Enfermedad Metabólica Clave")
contenido = [
    "• Causada por dieta desequilibrada y factores ambientales",
    "• pH ruminal < 5.6 afecta actividad microbiana",
    "• Relacionada con laminitis y otras patologías",
    "• Disminuye producción de leche y rentabilidad",
    "• Aumenta tasa de descartes y mortalidad"
]
agregar_contenido_texto(slide, contenido)

# Diapositiva 6: Ganadería de Precisión
slide = prs.slides.add_slide(prs.slide_layouts[1])
agregar_titulo_diapositiva(slide, "Ganadería de Precisión (PLF)")
contenido = [
    "• Monitoreo en tiempo real del bienestar animal",
    "• Control de salud y producción",
    "• Evaluación del impacto medioambiental",
    "• Detección temprana de problemas",
    "• Toma de decisiones basada en datos"
]
agregar_contenido_texto(slide, contenido)

# Diapositiva 7: Tecnología - Bolos Intraruminales
slide = prs.slides.add_slide(prs.slide_layouts[1])
agregar_titulo_diapositiva(slide, "Bolos Intraruminales")
contenido = [
    "• Dispositivos de monitoreo continuo",
    "• Miden temperatura ruminal en tiempo real",
    "• Detectan comportamientos anormales",
    "• Predicen ventanas óptimas de inseminación",
    "• Herramienta clave para prevención de enfermedades"
]
agregar_contenido_texto(slide, contenido)

# Diapositiva 8: Objetivo General
slide = prs.slides.add_slide(prs.slide_layouts[1])
agregar_titulo_diapositiva(slide, "Objetivo General")
textbox = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(8), Inches(3))
text_frame = textbox.text_frame
text_frame.word_wrap = True
p = text_frame.paragraphs[0]
p.text = "Describir variables fisiológicas registradas mediante el uso de bolos intraruminales en vacas lecheras Bos taurus x Bos indicus mantenidas en el trópico húmedo, con el propósito de recopilar información relacionada con temperatura y pH ruminal."
p.font.size = Pt(20)
p.alignment = PP_ALIGN.CENTER

# Diapositiva 9: Objetivos Específicos
slide = prs.slides.add_slide(prs.slide_layouts[1])
agregar_titulo_diapositiva(slide, "Objetivos Específicos")
contenido = [
    "1. Analizar la variación de temperatura intraruminal",
    "2. Evaluar la influencia del estrés térmico mediante ITH",
    "3. Comparar tiempos de recuperación térmica post-ingesta de agua",
    "4. Establecer relación entre temperatura y pH ruminal"
]
agregar_contenido_texto(slide, contenido)

# Diapositiva 10: Metodología - Lugar de Estudio
slide = prs.slides.add_slide(prs.slide_layouts[1])
agregar_titulo_diapositiva(slide, "Metodología: Lugar de Estudio")
contenido = [
    "• Universidad EARTH, Guácimo, Limón, Costa Rica",
    "• Coordenadas: 10°13'04\"N 83°35'54\"E",
    "• Elevación: 35 msnm",
    "• Temperatura promedio: 25°C",
    "• Humedad relativa: 84.62%",
    "• Precipitación anual: 2,588.10 mm"
]
agregar_contenido_texto(slide, contenido)

# Diapositiva 11: Diseño Experimental
slide = prs.slides.add_slide(prs.slide_layouts[1])
agregar_titulo_diapositiva(slide, "Diseño Experimental")
contenido = [
    "• Estudio observacional longitudinal",
    "• 10 vacas Bos taurus x Bos indicus",
    "• Dispositivos Moonsyst® (Irlanda)",
    "• Sistema semi-estabulado con rotación",
    "• Dieta: 3 kg ensilaje + 8 kg concentrado/día"
]
agregar_contenido_texto(slide, contenido)

# Diapositiva 12: Variables Medidas
slide = prs.slides.add_slide(prs.slide_layouts[1])
agregar_titulo_diapositiva(slide, "Variables Medidas")
contenido = [
    "• Temperatura ruminal (continua)",
    "• Temperatura rectal (periódica)",
    "• pH ruminal (sondeo nasogástrico)",
    "• Frecuencia respiratoria",
    "• Temperatura y humedad ambiental (ITH)",
    "• Evaluación de boñiga (escala 1-5)"
]
agregar_contenido_texto(slide, contenido)

# Diapositiva 13: Resultados - Temperatura Ruminal
slide = prs.slides.add_slide(prs.slide_layouts[1])
agregar_titulo_diapositiva(slide, "Resultados: Temperatura Ruminal")
contenido = [
    "• Rango promedio: 38-41°C",
    "• Descensos de hasta 2.3°C post-ingesta de agua",
    "• Tiempo de recuperación: 26.22 minutos (promedio)",
    "• Patrón circadiano evidente",
    "• Fluctuaciones diurnas vs nocturnas"
]
agregar_contenido_texto(slide, contenido)

# Diapositiva 14: Correlación Temperatura-pH
slide = prs.slides.add_slide(prs.slide_layouts[1])
agregar_titulo_diapositiva(slide, "Correlación Temperatura-pH Ruminal")
contenido = [
    "• Correlación positiva identificada",
    "• Respuesta interdependiente a variaciones climáticas",
    "• Ambos parámetros afectados por metabolismo",
    "• Indicadores complementarios de salud ruminal",
    "• Útiles para detección temprana de acidosis"
]
agregar_contenido_texto(slide, contenido)

# Diapositiva 15: Índice de Temperatura y Humedad (ITH)
slide = prs.slides.add_slide(prs.slide_layouts[1])
agregar_titulo_diapositiva(slide, "Índice de Temperatura y Humedad (ITH)")
contenido = [
    "• Alertas de hipertermia: ITH 79-81",
    "• Rango crítico de estrés calórico severo",
    "• Impacto directo en temperatura ruminal",
    "• Herramienta predictiva de estrés térmico",
    "• Permite tomar medidas preventivas"
]
agregar_contenido_texto(slide, contenido)

# Diapositiva 16: Efectos del Ciclo Productivo
slide = prs.slides.add_slide(prs.slide_layouts[1])
agregar_titulo_diapositiva(slide, "Temperatura Ruminal y Ciclo Productivo")
contenido = [
    "• Pre-parto: temperatura estable",
    "• Post-parto: temperatura estable",
    "• Pico de lactancia: aumento moderado",
    "• Relacionado con mayor demanda energética",
    "• Mayor actividad metabólica en lactancia"
]
agregar_contenido_texto(slide, contenido)

# Diapositiva 17: Implicaciones Prácticas
slide = prs.slides.add_slide(prs.slide_layouts[1])
agregar_titulo_diapositiva(slide, "Implicaciones Prácticas")
contenido = [
    "• Monitoreo continuo mejora bienestar animal",
    "• Detección temprana de problemas metabólicos",
    "• Optimización de manejo nutricional",
    "• Reducción de pérdidas productivas",
    "• Mejora en toma de decisiones del ganadero"
]
agregar_contenido_texto(slide, contenido)

# Diapositiva 18: Conclusiones
slide = prs.slides.add_slide(prs.slide_layouts[1])
agregar_titulo_diapositiva(slide, "Conclusiones")
contenido = [
    "• Bolos intraruminales: herramienta efectiva de monitoreo",
    "• Condiciones ambientales influyen en dinámica ruminal",
    "• ITH es predictor confiable de estrés térmico",
    "• Correlación temperatura-pH útil para diagnóstico",
    "• Tecnología de precisión esencial para ganadería tropical"
]
agregar_contenido_texto(slide, contenido)

# Diapositiva 19: Recomendaciones
slide = prs.slides.add_slide(prs.slide_layouts[1])
agregar_titulo_diapositiva(slide, "Recomendaciones")
contenido = [
    "• Implementar sistemas de monitoreo continuo",
    "• Establecer protocolos de manejo basados en ITH",
    "• Ajustar dietas según temperatura ruminal",
    "• Proveer acceso constante a agua fresca",
    "• Integrar tecnología PLF en sistemas tropicales"
]
agregar_contenido_texto(slide, contenido)

# Diapositiva 20: Agradecimientos
slide = prs.slides.add_slide(prs.slide_layouts[6])
background = slide.shapes.add_shape(1, 0, 0, prs.slide_width, prs.slide_height)
background.fill.solid()
background.fill.fore_color.rgb = RGBColor(0, 51, 102)

title_box = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(1))
title_frame = title_box.text_frame
p = title_frame.paragraphs[0]
p.text = "¡Gracias por su atención!"
p.font.size = Pt(44)
p.font.bold = True
p.font.color.rgb = RGBColor(255, 255, 255)
p.alignment = PP_ALIGN.CENTER

contact_box = slide.shapes.add_textbox(Inches(1), Inches(4), Inches(8), Inches(2))
contact_frame = contact_box.text_frame
contact_frame.word_wrap = True
p2 = contact_frame.paragraphs[0]
p2.text = "Juan Diego Quiroa Contreras\nJuan Carlos Villeda Guerra\n\nUniversidad EARTH\n2025"
p2.font.size = Pt(20)
p2.font.color.rgb = RGBColor(255, 255, 255)
p2.alignment = PP_ALIGN.CENTER

# Guardar presentación
prs.save('/vercel/sandbox/Presentacion_Tesis_Bolos_Intraruminales.pptx')
print("✓ Presentación creada exitosamente: Presentacion_Tesis_Bolos_Intraruminales.pptx")
print(f"✓ Total de diapositivas: {len(prs.slides)}")
