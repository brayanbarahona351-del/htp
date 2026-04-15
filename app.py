import streamlit as st
import pandas as pd
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from io import BytesIO
from PIL import Image

# --- CONFIGURACIÓN DE PÁGINA ---
st.set_page_config(page_title="Sistema Clínico HTP Pro", layout="wide")

if 'revision' not in st.session_state:
    st.session_state.revision = 0

def reset_form():
    st.session_state.revision += 1
    st.rerun()

# --- MOTOR DE INTERPRETACIÓN PROYECTIVA (Basado en Buck y Hammer) ---
# Aquí puedes agregar más rasgos según tu manual físico
DICCIONARIO_HTP = {
    "🏠 LA CASA (Ambiente Familiar)": {
        "Puerta muy pequeña o ausente": {
            "causa": "Reticencia a interactuar con el entorno. Aislamiento emocional.",
            "razon": "Indica dificultad para permitir el acceso a su intimidad o conflictos en el hogar.",
            "plan": "Explorar dinámica familiar y fomentar la apertura gradual mediante confianza."
        },
        "Ventanas cerradas, con barrotes o sin ventanas": {
            "causa": "Actitud defensiva, hostilidad o tendencias paranoides leves.",
            "razon": "Sentimiento de estar atrapado o necesidad de protegerse del escrutinio externo.",
            "plan": "Técnicas de reducción de ansiedad y exploración de figuras amenazantes en el hogar."
        },
        "Humo muy denso en la chimenea": {
            "causa": "Tensión interna intensa, conflictos familiares o angustia.",
            "razon": "Refleja un ambiente familiar asfixiante o acumulación de frustraciones.",
            "plan": "Terapia de expresión emocional y resolución de conflictos intrafamiliares."
        }
    },
    "🌳 EL ÁRBOL (El Inconsciente y el Yo)": {
        "Raíces exageradas o como garras": {
            "causa": "Necesidad excesiva de arraigo, inseguridad o agresividad reprimida.",
            "razon": "Intento de aferrarse a la realidad ante el temor de perder el control.",
            "plan": "Técnicas de 'grounding' (anclaje) y exploración de traumas tempranos."
        },
        "Tronco con cicatrices, nudos o huecos": {
            "causa": "Traumas emocionales pasados que aún afectan el desarrollo.",
            "razon": "Marca experiencias dolorosas o abusos que el paciente siente que lo han 'marcado'.",
            "plan": "Procesamiento de trauma (TCC centrada en trauma) y resignificación de la historia de vida."
        },
        "Copa pequeña, caída o tipo sauce llorón": {
            "causa": "Desaliento, depresión, falta de ambición o sentimientos de inferioridad.",
            "razon": "Baja energía psíquica y dificultad para relacionarse con el mundo exterior.",
            "plan": "Activación conductual y fortalecimiento del autoconcepto."
        }
    },
    "🧍 LA PERSONA (Autoimagen e Interacción Social)": {
        "Omisión de manos o brazos": {
            "causa": "Sentimientos de culpa, impotencia o inadaptación social.",
            "razon": "Incapacidad percibida para actuar en el mundo o defenderse.",
            "plan": "Actividades de empoderamiento, entrenamiento en asertividad y manejo de la culpa."
        },
        "Ojos grandes, fijos o exagerados": {
            "causa": "Suspicacia, tendencias paranoides o hipervigilancia al entorno.",
            "razon": "Sensación de estar siendo observado, criticado o amenazado.",
            "plan": "Reducción de la hipervigilancia y validación de la seguridad actual del paciente."
        },
        "Figura muy pequeña o arrinconada": {
            "causa": "Inseguridad, retraimiento y sentimientos de minusvalía.",
            "razon": "Deseo inconsciente de pasar desapercibido por temor al rechazo.",
            "plan": "Ejercicios de autoafirmación y exposición social graduada."
        }
    }
}

# --- BARRA LATERAL ---
with st.sidebar:
    st.header("📋 Datos del Paciente")
    nombre = st.text_input("Nombre Completo", key=f"nom_{st.session_state.revision}")
    edad = st.number_input("Edad", 4, 99, 12, key=f"edad_{st.session_state.revision}")
    motivo = st.text_area("Motivo de Consulta", key=f"mot_{st.session_state.revision}")
    st.divider()
    
    st.header("📸 Subir Dibujo")
    foto_htp = st.file_uploader("Adjuntar fotografía del HTP", type=["jpg", "jpeg", "png"])
    
    if st.button("🗑️ Reiniciar Evaluación"): reset_form()

# --- ÁREA PRINCIPAL ---
st.title("Test Proyectivo HTP (Casa-Árbol-Persona)")
st.info("Seleccione los rasgos proyectivos identificados en el dibujo del paciente.")

# Generador de Checklists Dinámico
selecciones = []

col1, col2, col3 = st.columns(3)
columnas = [col1, col2, col3]

for i, (categoria, rasgos) in enumerate(DICCIONARIO_HTP.items()):
    with columnas[i]:
        st.subheader(categoria)
        for rasgo, info in rasgos.items():
            if st.checkbox(rasgo, key=f"{categoria}_{rasgo}_{st.session_state.revision}"):
                selecciones.append({
                    "Categoría": categoria,
                    "Rasgo": rasgo,
                    "Causa": info["causa"],
                    "Razón": info["razon"],
                    "Plan": info["plan"]
                })

st.divider()

if st.button("📈 GENERAR INTERPRETACIÓN PROYECTIVA"):
    if not selecciones:
        st.warning("⚠️ Seleccione al menos un rasgo proyectivo para generar el informe.")
    else:
        st.success("✅ Análisis Proyectivo Generado")
        
        # Mostrar en pantalla
        st.header("Interpretación Clínica")
        for s in selecciones:
            with st.expander(f"📌 {s['Categoría']} - {s['Rasgo']}"):
                st.write(f"**Causa Inconsciente:** {s['Causa']}")
                st.write(f"**Razón Clínica:** {s['Razón']}")
                st.write(f"**Sugerencia Terapéutica:** {s['Plan']}")
        
        # --- GENERACIÓN DEL REPORTE WORD ---
        doc = Document()
        sec = doc.sections[0]
        sec.top_margin = sec.bottom_margin = Inches(0.5)

        # Encabezado
        doc.add_heading('INFORME PSICOLÓGICO: TEST PROYECTIVO H-T-P', 0).alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.add_paragraph(f"Paciente: {nombre}\nEdad: {edad} años\nMotivo de Consulta: {motivo}").bold = True
        
        # Insertar Imagen si existe
        if foto_htp is not None:
            doc.add_heading('1. Registro Gráfico (Dibujo del Paciente)', level=1)
            # Procesar imagen para Word
            img = Image.open(foto_htp)
            img_byte_arr = BytesIO()
            img.save(img_byte_arr, format='PNG')
            img_byte_arr.seek(0)
            doc.add_picture(img_byte_arr, width=Inches(6.0))
        
        # Interpretación
        doc.add_heading('2. Interpretación Dinámica por Áreas', level=1)
        for s in selecciones:
            p = doc.add_paragraph()
            p.add_run(f"■ {s['Categoría']} - Rasgo: {s['Rasgo']}\n").bold = True
            p.add_run(f"Análisis Dinámico: {s['Razón']} {s['Causa']}\n")
            p.add_run(f"Directriz Terapéutica: {s['Plan']}")

        # Plan Adaptado a Honduras
        doc.add_heading('3. Plan de Intervención Contextualizado (Honduras)', level=1)
        doc.add_paragraph("Objetivo: Abordar los conflictos proyectados en el dibujo integrando el entorno familiar e institucional del evaluado.")
        
        p1 = doc.add_paragraph(style='List Bullet')
        p1.add_run("Técnica de Proyección Verbal (Entrevista): ").bold = True
        p1.add_run("Dado el contexto cultural donde la expresión emocional directa es difícil, utilizar las preguntas estándar del HTP de forma conversacional (Ej. '¿Quién vive en esta casa?', '¿Ese árbol está sano?').")
        
        p2 = doc.add_paragraph(style='List Bullet')
        p2.add_run("Abordaje del Trauma/Estrés Psicosocial: ").bold = True
        p2.add_run("Si el dibujo muestra signos de constricción o paranoia (común en entornos de inseguridad), validar el miedo como un mecanismo de supervivencia real antes de catalogarlo como patología.")
        
        p3 = doc.add_paragraph(style='List Bullet')
        p3.add_run("Integración Familiar: ").bold = True
        p3.add_run("Identificar figuras de apego seguro dentro del entorno familiar extenso (abuelos, tíos) para que actúen como contención emocional del paciente.")

        # Descarga
        w_buf = BytesIO()
        doc.save(w_buf)
        st.download_button("📥 DESCARGAR INFORME HTP (WORD)", w_buf.getvalue(), f"HTP_{nombre}.docx")
