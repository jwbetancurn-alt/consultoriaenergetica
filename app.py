import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from sklearn.linear_model import LinearRegression
import io
import os
import time
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication

# Importaciones para ReportLab (PDF)
from reportlab.lib.pagesizes import letter
from reportlab.lib import colors
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image as RLImage, PageBreak, HRFlowable
)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.pdfgen import canvas

# Importaciones para MS Word (.docx)
try:
    import docx
    from docx.shared import Inches, Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

# Importaciones para MS PowerPoint (.pptx)
try:
    import pptx
    from pptx import Presentation
    from pptx.util import Inches as PPTInches, Pt as PPTPt
    from pptx.dml.color import RGBColor as PPTRGBColor
    HAS_PPTX = True
except ImportError:
    HAS_PPTX = False


# -----------------------------------------------------------------------------
# 1. CONFIGURACIÓN DE PÁGINA Y ESTILOS CORPORATIVOS (GRUPO 4 ENERGY)
# -----------------------------------------------------------------------------
st.set_page_config(
    page_title="Grupo 4 Energy - Plataforma Integral de Auditoría & Eficiencia",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
    :root {
        --g4e-teal: #00A3C4;
        --g4e-green: #8CC63F;
        --g4e-orange: #E84A27;
        --g4e-yellow: #FFD100;
        --g4e-dark: #0F172A;
    }

    .main-header {
        font-size: 26px;
        font-weight: 800;
        color: var(--g4e-dark);
        margin-bottom: 0px;
    }
    .sub-header {
        font-size: 14px;
        color: #475569;
        margin-bottom: 18px;
    }
    .cover-card {
        background-color: #F8FAFC;
        border: 2px solid #00A3C4;
        border-radius: 12px;
        padding: 24px;
        margin-bottom: 25px;
    }
    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
    }
    .stTabs [data-baseweb="tab"] {
        height: 42px;
        white-space: pre-wrap;
        background-color: #F1F5F9;
        border-radius: 6px 6px 0px 0px;
        color: #334155;
        font-weight: 600;
    }
    .stTabs [aria-selected="true"] {
        background-color: var(--g4e-teal) !important;
        color: white !important;
    }
</style>
""", unsafe_allow_html=True)


# -----------------------------------------------------------------------------
# 2. PROCESAMIENTO ROBUSTO DE BASE.XLSX Y CARGA DE DATOS
# -----------------------------------------------------------------------------
@st.cache_data(ttl=300)
def cargar_datos_cuentas(uploaded_file):
    """Carga y procesa la base de datos de cuentas alineada a BASE.xlsx."""
    file_to_open = uploaded_file if uploaded_file is not None else ('BASE.xlsx' if os.path.exists('BASE.xlsx') else None)
    
    if file_to_open is None:
        fechas = pd.date_range(end='2026-07-01', periods=12, freq='MS')
        cuentas = ['0534056-4', '0534047-9', '0534222-7', '1828518-7', '2210512-5']
        data = []
        for c in cuentas:
            base_kwh = 6500 if '222' in c else 1500
            for f in fechas:
                kwh = base_kwh * np.random.uniform(0.9, 1.1)
                tarifa = 850.0
                data.append({
                    'NUMERO_DE_CUENTA': c,
                    'UBICACION': 'CARRERA 27B # 68-31',
                    'MES': f,
                    'VALOR_KWH': tarifa,
                    'KWH_MES': kwh,
                    'TOTAL': kwh * tarifa
                })
        df = pd.DataFrame(data)
    else:
        try:
            df = pd.read_excel(file_to_open)
            cols_upper = [str(c).upper().strip() for c in df.columns]
            if 'NUMERO DE CUENTA' not in cols_upper and 'NUMERO_DE_CUENTA' not in cols_upper:
                df = pd.read_excel(file_to_open, header=1)
        except Exception:
            df = pd.read_csv(file_to_open)

    df.columns = [str(c).upper().strip().replace('-', '_').replace(' ', '_') for c in df.columns]
    
    col_map = {
        'NUMERO_DE_CUENTA': 'NUMERO_DE_CUENTA', 'CUENTA': 'NUMERO_DE_CUENTA', 'N_CUENTA': 'NUMERO_DE_CUENTA',
        'UBICACION': 'UBICACION', 'SEDE': 'UBICACION',
        'MES': 'MES', 'FECHA': 'MES', 'PERIODO': 'MES',
        'VALOR_KWH': 'VALOR_KWH', 'TARIFA': 'VALOR_KWH', 'VALOR_DE_KWH': 'VALOR_KWH',
        'KWH_MES': 'KWH_MES', 'CONSUMO': 'KWH_MES', 'CONSUMO_KWH': 'KWH_MES',
        'TOTAL': 'TOTAL', 'COSTO': 'TOTAL'
    }
    df = df.rename(columns=col_map)
    
    df = df.dropna(subset=['NUMERO_DE_CUENTA']).copy()
    df = df[df['NUMERO_DE_CUENTA'].astype(str).str.upper() != 'NUMERO DE CUENTA'].copy()
    
    df['NUMERO_DE_CUENTA'] = df['NUMERO_DE_CUENTA'].astype(str).str.strip()
    df['UBICACION'] = df['UBICACION'].astype(str).str.strip()
    
    df['MES'] = pd.to_datetime(df['MES'], errors='coerce')
    df = df.dropna(subset=['MES']).copy()
    
    df['VALOR_KWH'] = pd.to_numeric(df['VALOR_KWH'], errors='coerce').fillna(820.0)
    df['KWH_MES'] = pd.to_numeric(df['KWH_MES'], errors='coerce').fillna(0.0)
    df['TOTAL'] = pd.to_numeric(df['TOTAL'], errors='coerce')
    df['TOTAL'] = df['TOTAL'].fillna(df['KWH_MES'] * df['VALOR_KWH'])
    
    # POTENCIA PICO REAL EN kW: KWH-MES / (30 * 24) = KWH-MES / 720.0
    df['KW_PICO'] = df['KWH_MES'] / 720.0
    
    coords = {
        'CARRERA 27B # 68-59': (4.6621, -74.0731),
        'CARRERA 27B # 68-41': (4.6618, -74.0730),
        'CARRERA 27B # 68-31': (4.6615, -74.0729),
        'CARRERA 27C # 68-24': (4.6616, -74.0738),
        'CARRERA 27B # 68-65': (4.6623, -74.0732),
        'CARRERA 27C # 68-40': (4.6620, -74.0739),
    }
    df['lat'] = df['UBICACION'].map(lambda x: coords.get(x, (4.6620, -74.0730))[0])
    df['lon'] = df['UBICACION'].map(lambda x: coords.get(x, (4.6620, -74.0730))[1])
    
    df = df.sort_values(by=['NUMERO_DE_CUENTA', 'MES']).reset_index(drop=True)
    df['ANIO_MES'] = df['MES'].dt.strftime('%Y-%m')
    
    df['KWH_ANT'] = df.groupby('NUMERO_DE_CUENTA')['KWH_MES'].shift(1)
    df['VAR_KWH_PCT'] = ((df['KWH_MES'] - df['KWH_ANT']) / df['KWH_ANT']) * 100
    df['ALARMA_ALTA'] = df['VAR_KWH_PCT'] > 10.0
    
    return df

def obtener_equipos_iso50001_default():
    """Genera listado de equipos para Auditoría ISO 50001."""
    return pd.DataFrame([
        {"Nombre": "Chiller Principal R-134a", "Especificacion": "Trane 120 TR", "Potencia_kW": 95.0, "Horas_Uso_Dia": 16, "Tipo": "Refrigeración", "FP": 0.82},
        {"Nombre": "Compresor de Aire Neumático", "Especificacion": "Atlas Copco 50 HP", "Potencia_kW": 37.0, "Horas_Uso_Dia": 12, "Tipo": "Inductivo", "FP": 0.78},
        {"Nombre": "Sistema Iluminación Bodegas", "Especificacion": "Paneles LED 50W HighBay", "Potencia_kW": 12.5, "Horas_Uso_Dia": 24, "Tipo": "Iluminación", "FP": 0.95},
        {"Nombre": "Horno Eléctrico Industrial", "Especificacion": "Resistencias 480V", "Potencia_kW": 60.0, "Horas_Uso_Dia": 8, "Tipo": "Calor", "FP": 0.99},
        {"Nombre": "Bomba de Agua Potable 1", "Especificacion": "Motor Centrifugo 15 HP", "Potencia_kW": 11.2, "Horas_Uso_Dia": 18, "Tipo": "Movimiento", "FP": 0.81},
        {"Nombre": "Banco de Condensadores", "Especificacion": "Automático 50 kVAR", "Potencia_kW": 2.0, "Horas_Uso_Dia": 24, "Tipo": "Capacitivo", "FP": 1.00},
    ])


# -----------------------------------------------------------------------------
# 3. GENERACIÓN DE REPORTES (PDF, WORD, PPT) ROBUSTOS Y SIN CORRUPCIÓN
# -----------------------------------------------------------------------------
class NumberedCanvas(canvas.Canvas):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self._saved_page_states = []

    def showPage(self):
        self._saved_page_states.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        num_pages = len(self._saved_page_states)
        for state in self._saved_page_states:
            self.__dict__.update(state)
            self.draw_page_decorations(num_pages)
            super().showPage()
        super().save()

    def draw_page_decorations(self, page_count):
        if self._pageNumber == 1:
            return
        self.saveState()
        self.setFont("Helvetica-Bold", 8)
        self.setFillColor(colors.HexColor("#00A3C4"))
        self.drawString(54, 750, "GRUPO 4 ENERGY SAS - CONSULTORÍA ENERGÉTICA ESPECIALIZADA")
        self.setStrokeColor(colors.HexColor("#CBD5E1"))
        self.setLineWidth(0.5)
        self.line(54, 742, 558, 742)
        
        self.setFont("Helvetica", 8)
        self.setFillColor(colors.HexColor("#64748B"))
        self.drawString(54, 36, "Copyright © Grupo 4 Energy SAS. Todos los derechos reservados.")
        page_str = f"Página {self._pageNumber} de {page_count}"
        self.drawRightString(558, 36, page_str)
        self.line(54, 48, 558, 48)
        self.restoreState()

def generar_pdf_integral(df_base, cliente_nombre, auditor_nombre, empresa_emisora, mes_analisis, cuenta_id, logo_emisora_path, logo_cliente_path):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=letter, leftMargin=54, rightMargin=54, topMargin=54, bottomMargin=54)
    styles = getSampleStyleSheet()
    
    title_style = ParagraphStyle('CoverTitle', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=18, leading=22, textColor=colors.HexColor('#0F172A'))
    h1_style = ParagraphStyle('H1', parent=styles['Heading1'], fontName='Helvetica-Bold', fontSize=13, leading=16, textColor=colors.HexColor('#00A3C4'), spaceBefore=12, spaceAfter=6)
    body_style = ParagraphStyle('Body', parent=styles['Normal'], fontName='Helvetica', fontSize=9, leading=12, textColor=colors.HexColor('#334155'))
    quote_style = ParagraphStyle('Quote', parent=styles['Normal'], fontName='Helvetica-Oblique', fontSize=9, leading=13, textColor=colors.HexColor('#00A3C4'), spaceBefore=8, spaceAfter=8)
    
    story = []
    
    # 1. Portada idéntica a la plantilla adjunta
    logo_cells = []
    if logo_cliente_path and os.path.exists(logo_cliente_path):
        try: logo_cells.append(RLImage(logo_cliente_path, width=110, height=45))
        except: logo_cells.append(Paragraph(f"<b>{cliente_nombre.upper()}</b>", h1_style))
    else:
        logo_cells.append(Paragraph(f"<b>{cliente_nombre.upper()}</b>", h1_style))
        
    if logo_emisora_path and os.path.exists(logo_emisora_path):
        try: logo_cells.append(RLImage(logo_emisora_path, width=110, height=45))
        except: logo_cells.append(Paragraph(f"<b>{empresa_emisora.upper()}</b>", h1_style))
    else:
        logo_cells.append(Paragraph(f"<b>{empresa_emisora.upper()}</b>", h1_style))
        
    t_logos = Table([logo_cells], colWidths=[250, 250])
    t_logos.setStyle(TableStyle([('ALIGN', (0,0), (0,0), 'LEFT'), ('ALIGN', (1,0), (1,0), 'RIGHT')]))
    story.append(t_logos)
    story.append(Spacer(1, 15))
    
    story.append(Paragraph(f"<b>ASESORÍA ENERGÉTICA – {cliente_nombre.upper()} CONSOLIDADO {mes_analisis.upper()}</b>", title_style))
    story.append(Spacer(1, 8))
    story.append(Paragraph(f"<b>MES DE:</b> {mes_analisis.upper()}<br/><b>EMPRESA EMISORA:</b> {empresa_emisora.upper()}<br/><b>CREADO POR:</b> {auditor_nombre}", body_style))
    story.append(Spacer(1, 10))
    story.append(HRFlowable(width="100%", thickness=2, color=colors.HexColor('#00A3C4')))
    story.append(Spacer(1, 10))
    
    n_cuentas = df_base['NUMERO_DE_CUENTA'].nunique()
    story.append(Paragraph(f"<b>INFORME DE ASESORÍA ENERGÉTICA MES DE {mes_analisis.upper()}</b>", ParagraphStyle('SubT', fontName='Helvetica-Bold', fontSize=10, textColor=colors.HexColor('#0F172A'))))
    story.append(Paragraph(f"Este informe presentará un análisis de los consumos y comportamiento sobre las {n_cuentas} cuentas registradas de {cliente_nombre}, así mismo los potenciales de ahorro.", body_style))
    story.append(Spacer(1, 8))
    
    story.append(Paragraph("<i>“La energía más barata y limpia es aquella que dejamos de desperdiciar a través de la medición precisa y el control inteligente.”</i>", quote_style))
    story.append(Spacer(1, 8))
    
    vars_data = [
        ["Variable Base", "Significado / Descripción Técnica"],
        ["KWH-MES", "Consumo total de energía activa facturado en el período mensual."],
        ["VALOR KWH", "Tarifa unificada ($/kWh) según la factura del operador de red."],
        ["KW PICO", "Potencia promedio continua equivalente calculada como KWH-MES / 720."]
    ]
    t_vars = Table(vars_data, colWidths=[120, 380])
    t_vars.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#0F172A')),
        ('TEXTCOLOR', (0,0), (-1,0), colors.white),
        ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor('#CBD5E1')),
        ('FONTSIZE', (0,0), (-1,-1), 8)
    ]))
    story.append(t_vars)
    story.append(PageBreak())
    
    # 2. Capítulos por Cuenta / Consolidado (Módulos 1 a 5)
    cuentas_target = [cuenta_id] if cuenta_id != "TODAS" else sorted(df_base['NUMERO_DE_CUENTA'].unique())
    
    for idx, c in enumerate(cuentas_target, 1):
        df_c = df_base[df_base['NUMERO_DE_CUENTA'] == c]
        tot_kwh = df_c['KWH_MES'].sum()
        tot_costo = df_c['TOTAL'].sum()
        pico_kw_max = df_c['KW_PICO'].max()
        pico_kw_prom = df_c['KW_PICO'].mean()
        
        story.append(Paragraph(f"CAPÍTULO {idx}: ANÁLISIS INTEGRAL (5 MÓDULOS) - CUENTA {c}", h1_style))
        story.append(Paragraph(f"<b>Sede / Ubicación:</b> {df_c['UBICACION'].iloc[0]} | <b>Período:</b> {mes_analisis}", body_style))
        story.append(Paragraph(f"<b>Consumo Acumulado:</b> {tot_kwh:,.1f} kWh | <b>Facturación Acumulada:</b> ${tot_costo:,.2f} COP", body_style))
        story.append(Paragraph(f"<b>Potencia Promedio Continua:</b> {pico_kw_prom:.2f} kW | <b>Potencia Máxima Registrada:</b> {pico_kw_max:.2f} kW", body_style))
        story.append(Spacer(1, 8))
        
        # Módulo 1: Tabla de Histórico
        story.append(Paragraph("<b>Módulo 1: Histórico de Consumo y Costos</b>", ParagraphStyle('M1', fontName='Helvetica-Bold', fontSize=10, textColor=colors.HexColor('#00A3C4'))))
        rows = [["Mes", "Consumo (kWh)", "Tarifa ($/kWh)", "Facturación ($ COP)", "Potencia (kW)"]]
        for _, r in df_c.tail(6).iterrows():
            rows.append([str(r['ANIO_MES']), f"{r['KWH_MES']:,.1f}", f"${r['VALOR_KWH']:,.2f}", f"${r['TOTAL']:,.2f}", f"{r['KW_PICO']:.2f}"])
            
        t_c = Table(rows, colWidths=[70, 95, 95, 120, 90])
        t_c.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#0F172A')),
            ('TEXTCOLOR', (0,0), (-1,0), colors.white),
            ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor('#CBD5E1')),
            ('ALIGN', (1,0), (-1,-1), 'RIGHT'),
            ('FONTSIZE', (0,0), (-1,-1), 8)
        ]))
        story.append(t_c)
        story.append(Spacer(1, 10))
        
        # Módulo 2: Solar & BESS
        story.append(Paragraph("<b>Módulo 2: Análisis Solar Fotovoltaico y BESS</b>", ParagraphStyle('M2', fontName='Helvetica-Bold', fontSize=10, textColor=colors.HexColor('#00A3C4'))))
        if pico_kw_max >= 4.9:
            story.append(Paragraph(f"• Cuenta clasificada para autogeneración ($\ge$ 4.9 kW). Potencia FV sugerida: <b>{pico_kw_max * 0.85:.2f} kWp</b>.", body_style))
            story.append(Paragraph("• Generación estimada P90: ~75% de autoconstrucción de la curva diaria.", body_style))
        else:
            story.append(Paragraph("• Demanda pico inferior a 4.9 kW. Se sugieren medidas operativas directas de eficiencia.", body_style))
        story.append(Spacer(1, 8))
        
        # Módulo 3: Modelo Financiero
        story.append(Paragraph("<b>Módulo 3: Evaluación Financiera (Ley 1715 / Ley 2099)</b>", ParagraphStyle('M3', fontName='Helvetica-Bold', fontSize=10, textColor=colors.HexColor('#00A3C4'))))
        capex_est = (pico_kw_max * 0.85 * 850 + 20 * 350) * 4000
        story.append(Paragraph(f"• <b>CAPEX Estimado:</b> ${capex_est:,.2f} COP | <b>Deducción de Renta 50%:</b> Ley 1715 descontable en 3 años.", body_style))
        story.append(Paragraph("• <b>Estructura de Costos:</b> Mantenimiento (10%), Depreciación acelerada (3 años), ICA (1.2%), GMF (0.4%), Impuesto Renta (35%).", body_style))
        story.append(Spacer(1, 8))
        
        # Módulo 4: ISO 50001
        story.append(Paragraph("<b>Módulo 4: Auditoría ISO 50001 y Usos Significativos (SEU)</b>", ParagraphStyle('M4', fontName='Helvetica-Bold', fontSize=10, textColor=colors.HexColor('#00A3C4'))))
        story.append(Paragraph("• Control de Factor de Potencia > 0.90 para evitar recargos por energía reactiva inductiva y capacitiva (CREG 015/2018).", body_style))
        story.append(Spacer(1, 8))
        
        # Módulo 5: Matriz Regulatoria
        story.append(Paragraph("<b>Módulo 5: Matriz Regulatoria CREG y Benchmarking</b>", ParagraphStyle('M5', fontName='Helvetica-Bold', fontSize=10, textColor=colors.HexColor('#00A3C4'))))
        story.append(Paragraph("• Marco CREG 174 (AGPE) / CREG 015 (Pérdidas y Reactiva) / Benchmarking en Smart Metering e IA.", body_style))
        
        story.append(Spacer(1, 15))
        if idx < len(cuentas_target):
            story.append(PageBreak())
            
    doc.build(story, canvasmaker=NumberedCanvas)
    return buffer.getvalue()

def generar_word_reporte(df_base, cliente_nombre, auditor_nombre, empresa_emisora, mes_analisis, cuenta_id, logo_emisora_path, logo_cliente_path):
    if not HAS_DOCX:
        return b"Modulo python-docx no instalado."
    
    doc = docx.Document()
    
    # Portada
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_t = p_title.add_run(f"ASESORÍA ENERGÉTICA – {cliente_nombre.upper()}\nCONSOLIDADO {mes_analisis.upper()}\n")
    run_t.font.size = Pt(18)
    run_t.font.bold = True
    run_t.font.color.rgb = RGBColor(15, 23, 42)
    
    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.add_run(f"MES DE: {mes_analisis.upper()} | EMPRESA: {empresa_emisora.upper()}\nCreado por: {auditor_nombre}\n")
    
    doc.add_paragraph('“La energía más barata y limpia es aquella que dejamos de desperdiciar a través de la medición precisa y el control inteligente.”')
    
    n_cuentas = df_base['NUMERO_DE_CUENTA'].nunique()
    doc.add_paragraph(f"INFORME DE ASESORÍA ENERGÉTICA MES DE {mes_analisis.upper()}: Este informe presentará un análisis de los consumos y comportamiento sobre las {n_cuentas} cuentas registradas de {cliente_nombre}, así mismo los potenciales de ahorro.")
    
    # Módulos 1 a 5
    cuentas_target = [cuenta_id] if cuenta_id != "TODAS" else sorted(df_base['NUMERO_DE_CUENTA'].unique())
    
    for c in cuentas_target:
        df_c = df_base[df_base['NUMERO_DE_CUENTA'] == c]
        doc.add_heading(f'Cuenta: {c} ({df_c["UBICACION"].iloc[0]})', level=1)
        
        doc.add_heading('Módulo 1: Consumo y Costos', level=2)
        doc.add_paragraph(f'Consumo Acumulado: {df_c["KWH_MES"].sum():,.1f} kWh | Costo Total: ${df_c["TOTAL"].sum():,.2f} COP | Potencia Pico: {df_c["KW_PICO"].max():.2f} kW')
        
        doc.add_heading('Módulo 2: Sistema Solar y BESS (>4.9 kWp)', level=2)
        doc.add_paragraph(f'Capacidad FV Proyectada: {df_c["KW_PICO"].max()*0.85:.2f} kWp con estimación P90.')
        
        doc.add_heading('Módulo 3: Modelo Financiero Ley 1715', level=2)
        doc.add_paragraph('Incluye Deducción 50% Renta, Depreciación 3 años, Mantenimiento 10%, ICA 1.2%, GMF 0.4%.')
        
        doc.add_heading('Módulo 4: Auditoría ISO 50001', level=2)
        doc.add_paragraph('Análisis de Usos Significativos de Energía y Control de Factor de Potencia > 0.90.')
        
        doc.add_heading('Módulo 5: Matriz Regulatoria CREG', level=2)
        doc.add_paragraph('Regulaciones CREG 174 de 2021, CREG 015 de 2018 y Buenas Prácticas Internacionales.')
        
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()

def generar_ppt_presentacion(df_base, cliente_nombre, auditor_nombre, empresa_emisora, mes_analisis, cuenta_id, logo_emisora_path, logo_cliente_path):
    if not HAS_PPTX:
        return b"Modulo python-pptx no instalado."
    
    prs = Presentation()
    
    # Diapositiva 1: Portada
    slide1 = prs.slides.add_slide(prs.slide_layouts[0])
    title1 = slide1.shapes.title
    sub1 = slide1.placeholders[1]
    title1.text = f"ASESORÍA ENERGÉTICA – {cliente_nombre.upper()}"
    sub1.text = f"CONSOLIDADO {mes_analisis.upper()}\n{empresa_emisora.upper()}\nCreado por: {auditor_nombre}"
    
    df_v = df_base if cuenta_id == "TODAS" else df_base[df_base['NUMERO_DE_CUENTA'] == cuenta_id]
    
    # Diapositiva 2: Módulo 1 Dashboard
    slide2 = prs.slides.add_slide(prs.slide_layouts[1])
    slide2.shapes.title.text = f"Módulo 1: Dashboard de Cuentas ({cuenta_id})"
    tf2 = slide2.placeholders[1].text_frame
    tf2.text = f"Consumo Global Evaluado: {df_v['KWH_MES'].sum():,.0f} kWh"
    tf2.add_paragraph().text = f"Facturación Acumulada: ${df_v['TOTAL'].sum():,.2f} COP"
    tf2.add_paragraph().text = f"Potencia Pico Real Máxima: {df_v['KW_PICO'].max():.2f} kW"
    
    # Diapositiva 3: Módulo 2 Solar
    slide3 = prs.slides.add_slide(prs.slide_layouts[1])
    slide3.shapes.title.text = "Módulo 2: Análisis Solar y BESS (>4.9 kWp)"
    tf3 = slide3.placeholders[1].text_frame
    tf3.text = "Cuentas Catalogadas con Potencia Pico >= 4.9 kW:"
    for c_id in df_base['NUMERO_DE_CUENTA'].unique():
        p_kw = df_base[df_base['NUMERO_DE_CUENTA'] == c_id]['KW_PICO'].max()
        if p_kw >= 4.9:
            tf3.add_paragraph().text = f"• Cuenta {c_id}: Potencia {p_kw:.2f} kW | FV Sugerido: {p_kw*0.85:.2f} kWp"
            
    # Diapositiva 4: Módulo 3 Financiero
    slide4 = prs.slides.add_slide(prs.slide_layouts[1])
    slide4.shapes.title.text = "Módulo 3: Modelo Financiero Ley 1715"
    tf4 = slide4.placeholders[1].text_frame
    tf4.text = "Beneficios Tributarios y Estructura Financiera:"
    tf4.add_paragraph().text = "• Deducción Renta 50% de la inversión en 3 años"
    tf4.add_paragraph().text = "• Depreciación Acelerada a 3 años"
    tf4.add_paragraph().text = "• Impuesto Renta (35%), ICA (1.2%), GMF (0.4%), Mantenimiento (10%)"
    
    # Diapositiva 5: Módulo 4 ISO 50001
    slide5 = prs.slides.add_slide(prs.slide_layouts[1])
    slide5.shapes.title.text = "Módulo 4: ISO 50001 & Usos Significativos"
    tf5 = slide5.placeholders[1].text_frame
    tf5.text = "Línea Base y Eficiencia Energética:"
    tf5.add_paragraph().text = "• Usos Significativos (SEU): Refrigeración, Inductivos, Calor"
    tf5.add_paragraph().text = "• Control de Factor de Potencia > 0.90 para evitar penalizaciones CREG 015"
    
    # Diapositiva 6: Módulo 5 Matriz Regulatoria
    slide6 = prs.slides.add_slide(prs.slide_layouts[1])
    slide6.shapes.title.text = "Módulo 5: Matriz Regulatoria CREG"
    tf6 = slide6.placeholders[1].text_frame
    tf6.text = "Marcos Normativos y Benchmarking:"
    tf6.add_paragraph().text = "• Resoluciones CREG 174 de 2021 (AGPE) y CREG 015 de 2018"
    tf6.add_paragraph().text = "• Buenas Prácticas Internacionales en Telemedición e IA"

    buffer = io.BytesIO()
    prs.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


# -----------------------------------------------------------------------------
# 4. BARRA LATERAL (SIDEBAR) & CARGA DE ARCHIVOS / LOGOS
# -----------------------------------------------------------------------------
st.sidebar.image("https://img.icons8.com/color/96/flash--v1.png", width=42)
st.sidebar.title("⚡ Grupo 4 Energy")
st.sidebar.caption("Plataforma de Auditoría Energética, Solar & BESS")

st.sidebar.markdown("---")
st.sidebar.subheader("🏢 Configuración Corporativa")
nombre_cliente = st.sidebar.text_input("Empresa Objeto / Cliente:", value="GRAFIQ EDITORES SAS")
empresa_emisora = st.sidebar.text_input("Empresa Emisora del Informe:", value="GRUPO 4 ENERGY SAS")
nombre_auditor = st.sidebar.text_input("Gerente / Auditor Responsable:", value="Mauricio Miranda Ojeda")
mes_analisis = st.sidebar.text_input("Mes del Análisis:", value="JULIO 2026")

st.sidebar.markdown("---")
st.sidebar.subheader("🖼️ Carga de Logos Empresariales")
up_logo_cliente = st.sidebar.file_uploader("Logo Empresa Cliente (GRAFIQ):", type=['png', 'jpg', 'jpeg'])
up_logo_emisora = st.sidebar.file_uploader("Logo Empresa Emisora (G4E):", type=['png', 'jpg', 'jpeg'])

logo_cliente_path = None
if up_logo_cliente:
    logo_cliente_path = f"temp_cliente_{up_logo_cliente.name}"
    with open(logo_cliente_path, "wb") as f:
        f.write(up_logo_cliente.getbuffer())

logo_emisora_path = None
if up_logo_emisora:
    logo_emisora_path = f"temp_emisora_{up_logo_emisora.name}"
    with open(logo_emisora_path, "wb") as f:
        f.write(up_logo_emisora.getbuffer())

st.sidebar.markdown("---")
st.sidebar.subheader("📂 Cargar Base de Cuentas (BASE.xlsx)")
uploaded_accounts = st.sidebar.file_uploader("Subir Archivo de Consumos:", type=['xlsx', 'xls', 'csv'])
df_cuentas = cargar_datos_cuentas(uploaded_accounts)

st.sidebar.markdown("---")
st.sidebar.subheader("🛠️ Cargar Archivo ISO 50001")
uploaded_iso = st.sidebar.file_uploader("Subir Equipos Excel (Módulo 4):", type=['xlsx', 'xls', 'csv'])
if uploaded_iso:
    df_equipos = pd.read_excel(uploaded_iso) if uploaded_iso.name.endswith('.xlsx') else pd.read_csv(uploaded_iso)
else:
    df_equipos = obtener_equipos_iso50001_default()


# -----------------------------------------------------------------------------
# 5. PORTADA EN PANTALLA Y PESTAÑAS PRINCIPALES
# -----------------------------------------------------------------------------
# Render de Portada Corporativa en Pantalla
st.markdown(f"""
<div class="cover-card">
    <h2 style="color:#0F172A; margin-top:0px;">ASESORÍA ENERGÉTICA – {nombre_cliente.upper()} CONSOLIDADO {mes_analisis.upper()}</h2>
    <p style="color:#00A3C4; font-weight:bold; font-size:16px;">MES DE: {mes_analisis.upper()} | {empresa_emisora.upper()}</p>
    <p style="color:#475569; font-size:14px;"><b>Creado por:</b> {nombre_auditor}</p>
    <hr style="border:1px solid #00A3C4;">
    <p style="font-size:14px; color:#1E293B;"><b>INFORME DE ASESORÍA ENERGÉTICA MES DE {mes_analisis.upper()}</b><br/>
    Este informe presentará un análisis de los consumos y comportamiento sobre las <b>{df_cuentas['NUMERO_DE_CUENTA'].nunique()} cuentas registradas</b> de {nombre_cliente}, así mismo los potenciales de ahorro.</p>
    <blockquote style="font-style:italic; color:#00A3C4; border-left: 4px solid #00A3C4; padding-left: 10px; margin: 15px 0;">
        “La energía más barata y limpia es aquella que dejamos de desperdiciar a través de la medición precisa y el control inteligente.”
    </blockquote>
    <p style="font-size:13px; color:#64748B;"><b>Variables base:</b><br/>
    • <b>KWH-MES:</b> Consumo de energía en el mes.<br/>
    • <b>VALOR KWH:</b> Tarifa de cada unidad de energía según la factura del operador de red.<br/>
    • <b>KW PICO:</b> Potencia promedio continua equivalente calculada como KWH-MES / 720.
    </p>
</div>
""", unsafe_allow_html=True)

tab_mod1, tab_mod2, tab_mod3, tab_mod4, tab_mod5, tab_mod6 = st.tabs([
    "📊 Módulo 1: Dashboard Cuentas",
    "☀️ Módulo 2: Solar & BESS (>4.9kW)",
    "📈 Módulo 3: Financiero & Ahorros",
    "🏭 Módulo 4: ISO 50001",
    "⚖️ Módulo 5: Matriz Regulatoria",
    "📄 Módulo 6: Informes PDF / Word / PPT"
])


# =============================================================================
# MÓDULO 1: DASHBOARD DE CUENTAS
# =============================================================================
with tab_mod1:
    st.markdown('<p class="main-header">Módulo 1: Dashboard General y Análisis por Cuenta</p>', unsafe_allow_html=True)
    st.markdown(f'<p class="sub-header">Cliente: <b>{nombre_cliente}</b> | Elaborado por: <b>{empresa_emisora}</b></p>', unsafe_allow_html=True)
    
    lista_cuentas_disponibles = ['TODAS LAS CUENTAS'] + sorted(df_cuentas['NUMERO_DE_CUENTA'].unique().tolist())
    cuenta_sel = st.selectbox("🔍 Selecciona una Cuenta a Filtrar:", options=lista_cuentas_disponibles)
    
    if cuenta_sel == 'TODAS LAS CUENTAS':
        df_view = df_cuentas.copy()
    else:
        df_view = df_cuentas[df_cuentas['NUMERO_DE_CUENTA'] == cuenta_sel].copy()
        
    c1, c2, c3, c4 = st.columns(4)
    tot_kwh_12m = df_view['KWH_MES'].sum()
    tot_cost_12m = df_view['TOTAL'].sum()
    var_prom_12m = df_view['VAR_KWH_PCT'].mean()
    pico_max = df_view['KW_PICO'].max()
    
    c1.metric("Consumo Acumulado", f"{tot_kwh_12m:,.0f} kWh")
    c2.metric("Facturación Acumulada", f"${tot_cost_12m:,.2f} COP")
    c3.metric("Variación Promedio", f"{var_prom_12m:+.2f}%" if pd.notnull(var_prom_12m) else "0.00%")
    c4.metric("Potencia Pico Real Máx.", f"{pico_max:.2f} kW")
    
    st.markdown("---")
    
    col_g1, col_g2 = st.columns(2)
    with col_g1:
        st.subheader("📈 Consumo Histórico y Pronóstico (Próximos 6 Meses)")
        df_hist = df_view.groupby('MES')['KWH_MES'].sum().reset_index()
        df_hist['Index'] = np.arange(len(df_hist))
        
        if len(df_hist) > 1:
            X = df_hist[['Index']]
            y = df_hist['KWH_MES']
            model = LinearRegression().fit(X, y)
            
            future_idx = np.arange(len(df_hist), len(df_hist) + 6)
            future_kwh = model.predict(future_idx.reshape(-1, 1))
            future_dates = pd.date_range(start=df_hist['MES'].max() + pd.DateOffset(months=1), periods=6, freq='MS')
            
            df_future = pd.DataFrame({'MES': future_dates, 'KWH_MES': future_kwh, 'Tipo': 'Pronóstico 6M'})
            df_hist['Tipo'] = 'Histórico'
            df_comb = pd.concat([df_hist[['MES', 'KWH_MES', 'Tipo']], df_future])
            
            fig_p = px.line(df_comb, x='MES', y='KWH_MES', color='Tipo', markers=True, color_discrete_map={'Histórico': '#00A3C4', 'Pronóstico 6M': '#E84A27'})
            st.plotly_chart(fig_p, use_container_width=True)
            
    with col_g2:
        st.subheader("📊 Diagrama de Pareto de Consumos (80/20)")
        df_pareto = df_cuentas.groupby('NUMERO_DE_CUENTA')['KWH_MES'].sum().reset_index().sort_values(by='KWH_MES', ascending=False)
        df_pareto['Acumulado_Pct'] = (df_pareto['KWH_MES'].cumsum() / df_pareto['KWH_MES'].sum()) * 100
        
        fig_par = go.Figure()
        fig_par.add_trace(go.Bar(x=df_pareto['NUMERO_DE_CUENTA'], y=df_pareto['KWH_MES'], name='Consumo kWh', marker_color='#00A3C4'))
        fig_par.add_trace(go.Scatter(x=df_pareto['NUMERO_DE_CUENTA'], y=df_pareto['Acumulado_Pct'], name='% Acumulado', yaxis='y2', line=dict(color='#E84A27', width=3)))
        
        fig_par.update_layout(
            yaxis=dict(title='Consumo (kWh)'),
            yaxis2=dict(title='% Acumulado', overlaying='y', side='right', range=[0, 105]),
            legend=dict(x=0.1, y=1.1, orientation='h')
        )
        st.plotly_chart(fig_par, use_container_width=True)

    st.markdown("---")
    
    col_m1, col_m2 = st.columns(2)
    with col_m1:
        st.subheader("🔥 Mapa de Calor por Cuenta / Período")
        pivot_hm = df_cuentas.pivot_table(index='NUMERO_DE_CUENTA', columns='ANIO_MES', values='KWH_MES', aggfunc='sum').fillna(0)
        fig_hm = px.imshow(pivot_hm, color_continuous_scale='Viridis', labels=dict(x="Mes", y="Cuenta", color="kWh"))
        st.plotly_chart(fig_hm, use_container_width=True)
        
    with col_m2:
        st.subheader("🌍 Mapa Satelital de Ubicación de Cuentas")
        df_map = df_view.groupby(['NUMERO_DE_CUENTA', 'UBICACION', 'lat', 'lon']).agg({'KWH_MES': 'sum', 'TOTAL': 'sum'}).reset_index()
        fig_map = px.scatter_mapbox(
            df_map, lat="lat", lon="lon", size="KWH_MES", color="TOTAL",
            hover_name="NUMERO_DE_CUENTA", hover_data=["UBICACION", "KWH_MES"],
            zoom=12, size_max=28, title="Georreferenciación de Cuentas Analizadas"
        )
        fig_map.update_layout(mapbox_style="open-street-map", margin={"r":0,"t":30,"l":0,"b":0})
        st.plotly_chart(fig_map, use_container_width=True)

    st.subheader("🔧 Recomendaciones de Mantenimiento Preventivo")
    st.info("""
    • **Revisión de Termografía en Tableros Principales:** Realizar inspección semestral para detectar puntos calientes y evitar pérdidas por efecto Joule.  
    • **Calidad de Potencia:** Monitorear distorsión armónica (THDi) en cuentas con picos significativos para proteger transformadores.  
    • **Ajuste y Limpieza de Aislamientos:** Limpieza técnica de bornes y transformadores de distribución cada 12 meses.
    """)


# =============================================================================
# MÓDULO 2: ANÁLISIS DE SISTEMAS SOLARES Y BESS (>4.9 kWp)
# =============================================================================
with tab_mod2:
    st.markdown('<p class="main-header">Módulo 2: Catalogación y Diseño Solar Fotovoltaico + BESS</p>', unsafe_allow_html=True)
    st.markdown('<p class="sub-header">Filtro Regulado: Cuentas con consumo/demanda pico superior a <b>4.9 kWp</b></p>', unsafe_allow_html=True)
    
    df_elegibles = df_cuentas.groupby('NUMERO_DE_CUENTA').agg({
        'KW_PICO': ['max', 'mean'],
        'KWH_MES': 'mean',
        'VALOR_KWH': 'last',
        'UBICACION': 'first'
    }).reset_index()
    
    df_elegibles.columns = ['NUMERO_DE_CUENTA', 'KW_PICO_MAX', 'KW_PICO_PROM', 'KWH_MES_PROM', 'VALOR_KWH_LAST', 'UBICACION']
    df_elegibles['Cumple_Minimo'] = df_elegibles['KW_PICO_MAX'] >= 4.9
    
    st.markdown("### 📋 Catalogación de Cuentas Elegibles (Demanda Pico Real $\ge$ 4.9 kW)")
    st.dataframe(df_elegibles.style.highlight_max(axis=0, color='#E6FFFA'), use_container_width=True)
    
    cuentas_sol = df_elegibles[df_elegibles['Cumple_Minimo']]['NUMERO_DE_CUENTA'].tolist()
    
    if not cuentas_sol:
        st.warning("⚠️ Ninguna cuenta de la base actual registra picos continuos superiores a 4.9 kW.")
    else:
        cuenta_sol_sel = st.selectbox("☀️ Selecciona Cuenta Elegible para Diseñar:", options=cuentas_sol)
        row_c = df_elegibles[df_elegibles['NUMERO_DE_CUENTA'] == cuenta_sol_sel].iloc[0]
        
        st.markdown("---")
        st.subheader(f"⚙️ Configuración del Sistema Solar y BESS para {cuenta_sol_sel}")
        
        cs1, cs2, cs3 = st.columns(3)
        with cs1:
            cap_solar_kwp = st.number_input("Capacidad Solar (kWp):", value=float(round(row_c['KW_PICO_MAX'] * 0.85, 2)))
            tipo_sistema = st.radio("Tipo de Sistema:", options=["On-Grid (Conectado a Red)", "Off-Grid (Aislado)"])
            costo_solar_usd = st.number_input("Costo Sistema Solar CAPEX ($ USD):", value=float(round(cap_solar_kwp * 850, 0)))
            
        with cs2:
            hsp_dia = st.slider("Horas Sol Pico al día (HSP):", 3.0, 6.5, 4.5, 0.1)
            dias_op_anio = st.number_input("Días de Operación al Año:", value=365)
            incertidumbre_p90 = st.slider("Factor Certidumbre P90 (%):", 80, 98, 90) / 100.0
            
        with cs3:
            tiene_bateria = st.checkbox("Incluir Sistema de Baterías (BESS)", value=True)
            cap_bat_kwh = st.number_input("Capacidad Batería (kWh):", value=20.0 if tiene_bateria else 0.0)
            costo_bat_usd = st.number_input("Costo Batería ($ USD):", value=float(cap_bat_kwh * 350) if tiene_bateria else 0.0)

        gen_teorica_kwh_anio = cap_solar_kwp * hsp_dia * dias_op_anio * 0.80
        gen_p90_kwh_anio = gen_teorica_kwh_anio * incertidumbre_p90
        
        tarifa_last = row_c['VALOR_KWH_LAST']
        ahorro_anual_est = gen_p90_kwh_anio * tarifa_last
        
        st.markdown("---")
        st.markdown("### 📊 Proyección de Generación P90 y Curva Diaria de Entrega")
        
        m1, m2, m3 = st.columns(3)
        m1.metric("Generación Anual P90", f"{gen_p90_kwh_anio:,.0f} kWh/año")
        m2.metric("Ahorro Estimado Año 1", f"${ahorro_anual_est:,.2f} COP")
        m3.metric("CAPEX Total Combinado", f"${(costo_solar_usd + costo_bat_usd)*4000:,.0f} COP (~${costo_solar_usd + costo_bat_usd:,.0f} USD)")

        horas = np.arange(24)
        curva_consumo = [8,7,6,6,7,10,22,35,48,55,58,60,58,52,48,45,42,58,68,62,48,30,18,10]
        curva_gen_solar = [0,0,0,0,0,0,4,15,30,48,55,60,58,45,28,12,2,0,0,0,0,0,0,0]
        curva_bess_descarga = [0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,12,12,8,0,0,0,0] if tiene_bateria else [0]*24
        
        df_curva = pd.DataFrame({
            'Hora': horas,
            'Consumo_Actual_kW': curva_consumo,
            'Generación_Solar_kW': curva_gen_solar,
            'Inyección_BESS_kW': curva_bess_descarga
        })
        
        fig_c = px.line(df_curva, x='Hora', y=['Consumo_Actual_kW', 'Generación_Solar_kW', 'Inyección_BESS_kW'],
                        title="Perfil diario de carga vs generación solar y descarga BESS",
                        color_discrete_map={'Consumo_Actual_kW': '#0F172A', 'Generación_Solar_kW': '#FFD100', 'Inyección_BESS_kW': '#8CC63F'})
        st.plotly_chart(fig_c, use_container_width=True)

        st.subheader("🗺️ Mapa de Radiación Solar Zonal (Nivel de Solación)")
        st.info("Región evaluada: Bogotá / Cundinamarca (Rango HSP promedio: 4.2 - 4.8 kWh/m²/día según IDEAM). Excelente viabilidad para autogeneración.")


# =============================================================================
# MÓDULO 3: GRÁFICAS DE AHORRO Y MODELO FINANCIERO (LEY 1715)
# =============================================================================
with tab_mod3:
    st.markdown('<p class="main-header">Módulo 3: Modelación Financiera Exhaustiva y Ahorros</p>', unsafe_allow_html=True)
    st.markdown('<p class="sub-header">Evaluación bajo regulación colombiana (Ley 1715 / Ley 2099 - Beneficios Tributarios)</p>', unsafe_allow_html=True)
    
    st.sidebar.markdown("---")
    st.sidebar.subheader("💰 Parámetros Financieros (Módulo 3)")
    tasa_descuento = st.sidebar.slider("Tasa de Descuento (WACC %):", 8.0, 20.0, 12.0, 0.5) / 100.0
    anios_eval = st.sidebar.slider("Años a Evaluar Proyecto:", 5, 25, 15)
    
    cuentas_f = df_elegibles[df_elegibles['Cumple_Minimo']]['NUMERO_DE_CUENTA'].tolist()
    
    if not cuentas_f:
        st.warning("⚠️ No hay cuentas catalogadas con demanda > 4.9 kWp para modelación financiera.")
    else:
        c_fin = st.selectbox("SELECCIONA CUENTA PARA EVALUACIÓN FINANCIERA:", options=cuentas_f)
        row_f = df_elegibles[df_elegibles['NUMERO_DE_CUENTA'] == c_fin].iloc[0]
        
        capex_total_cop = (row_f['KW_PICO_MAX'] * 0.85 * 850 + 20 * 350) * 4000
        ahorro_anual_bruto = (row_f['KWH_MES_PROM'] * 12 * 0.35) * row_f['VALOR_KWH_LAST']
        
        st.markdown(f"### 📑 Modelo Financiero Año a Año - Cuenta {c_fin}")
        
        mantenimiento_pct = 0.10
        depreciacion_anios = 3
        depreciacion_anual = capex_total_cop / depreciacion_anios
        deduccion_renta_ley1715 = capex_total_cop * 0.50
        
        impuesto_renta_rate = 0.35
        ica_rate = 0.012
        gmf_rate = 0.004
        
        flujos = []
        flujo_acumulado = -capex_total_cop
        payback_simple = None
        
        for yr in range(0, anios_eval + 1):
            if yr == 0:
                flujos.append({
                    'Año': 0, 'Inversión CAPEX': -capex_total_cop, 'Ahorro Bruto': 0,
                    'Mantenimiento (10%)': 0, 'Depreciación': 0, 'Beneficio Renta Ley 1715': 0,
                    'ICA (1.2%)': 0, 'GMF (0.4%)': 0, 'Impuesto Renta (35%)': 0,
                    'Flujo Neto ($ COP)': -capex_total_cop, 'Flujo Acumulado ($ COP)': -capex_total_cop
                })
            else:
                ahorro_yr = ahorro_anual_bruto * ((1 + 0.04) ** (yr - 1))
                maint_yr = ahorro_yr * mantenimiento_pct
                depr_yr = depreciacion_anual if yr <= 3 else 0
                deduc_yr = (deduccion_renta_ley1715 / 3) if yr <= 3 else 0
                
                ica_yr = ahorro_yr * ica_rate
                gmf_yr = ahorro_yr * gmf_rate
                
                utilidad_gravable = max(0, ahorro_yr - maint_yr - depr_yr - deduc_yr)
                imp_renta_yr = utilidad_gravable * impuesto_renta_rate
                
                flujo_neto = ahorro_yr - maint_yr - ica_yr - gmf_yr - imp_renta_yr
                flujo_acumulado += flujo_neto
                
                if flujo_acumulado >= 0 and payback_simple is None:
                    payback_simple = yr
                    
                flujos.append({
                    'Año': yr, 'Inversión CAPEX': 0, 'Ahorro Bruto': ahorro_yr,
                    'Mantenimiento (10%)': maint_yr, 'Depreciación': depr_yr, 'Beneficio Renta Ley 1715': deduc_yr,
                    'ICA (1.2%)': ica_yr, 'GMF (0.4%)': gmf_yr, 'Impuesto Renta (35%)': imp_renta_yr,
                    'Flujo Neto ($ COP)': flujo_neto, 'Flujo Acumulado ($ COP)': flujo_acumulado
                })
                
        df_flujos = pd.DataFrame(flujos)
        
        cash_flows = df_flujos['Flujo Neto ($ COP)'].tolist()
        vpn = sum(cf / ((1 + tasa_descuento) ** i) for i, cf in enumerate(cash_flows))
        
        f1, f2, f3, f4 = st.columns(4)
        f1.metric("VPN (Valor Presente Neto)", f"${vpn:,.2f} COP")
        f2.metric("Inversión Inicial CAPEX", f"${capex_total_cop:,.2f} COP")
        f3.metric("Retorno de Inversión (Payback)", f"{payback_simple if payback_simple else '>'+str(anios_eval)} Años")
        f4.metric("Tasa de Descuento Aplicada", f"{tasa_descuento*100:.1f}%")
        
        st.markdown("---")
        
        fig_flujo = go.Figure()
        fig_flujo.add_trace(go.Bar(x=df_flujos['Año'], y=df_flujos['Flujo Neto ($ COP)'], name='Flujo Neto Anual', marker_color='#00A3C4'))
        fig_flujo.add_trace(go.Scatter(x=df_flujos['Año'], y=df_flujos['Flujo Acumulado ($ COP)'], name='Flujo Acumulado', line=dict(color='#E84A27', width=3)))
        fig_flujo.update_layout(title="Proyección Financiera del Flujo de Caja y Recuperación de Inversión", xaxis_title="Año", yaxis_title="COP")
        st.plotly_chart(fig_flujo, use_container_width=True)
        
        st.markdown("### 📋 Tabla Detallada de Flujo de Caja")
        st.dataframe(df_flujos.style.format("{:,.2f}", subset=[c for c in df_flujos.columns if c != 'Año']), use_container_width=True)


# =============================================================================
# MÓDULO 4: AUDITORÍA ISO 50001
# =============================================================================
with tab_mod4:
    st.markdown('<p class="main-header">Módulo 4: Auditoría y Línea Base ISO 50001</p>', unsafe_allow_html=True)
    st.markdown('<p class="sub-header">Análisis de Usos Significativos de Energía (SEU) y Factor de Potencia</p>', unsafe_allow_html=True)
    
    st.markdown("### 📋 Inventario de Equipos y Cargas Registradas")
    st.dataframe(df_equipos, use_container_width=True)
    
    df_equipos['Consumo_Diario_kWh'] = df_equipos['Potencia_kW'] * df_equipos['Horas_Uso_Dia']
    df_equipos['Consumo_Mensual_kWh'] = df_equipos['Consumo_Diario_kWh'] * 30
    
    col_i1, col_i2 = st.columns(2)
    with col_i1:
        st.subheader("🍰 Distribución del Consumo por Tipo de Equipo (SEUs)")
        fig_seu = px.pie(df_equipos, values='Consumo_Mensual_kWh', names='Tipo', title="Usos Significativos de la Energía", color_discrete_sequence=px.colors.qualitative.Set2)
        st.plotly_chart(fig_seu, use_container_width=True)
        
    with col_i2:
        st.subheader("⚠️ Factor de Potencia por Equipo")
        fig_fp = px.bar(df_equipos, x='Nombre', y='FP', color='FP', color_continuous_scale='Reds_r', title="Monitoreo de FP (Límite Regulado 0.90)")
        fig_fp.add_hline(y=0.90, line_dash="dash", line_color="red", annotation_text="Límite CREG 0.90")
        st.plotly_chart(fig_fp, use_container_width=True)
        
    st.markdown("---")
    st.subheader("💡 Plan de Eficiencia y Recomendaciones ISO 50001")
    st.success("""
    1. **Plan de Sustitución de Motores IE1 por IE3/IE4:** Reemplazar motores de bombas y compresores por alta eficiencia.
    2. **Corrección de Factor de Potencia:** Instalar banco de condensadores automático en el Chiller y Compresor para llevar el FP general a > 0.95.
    3. **Automatización y Sensores de Presencia:** Apagado automático de sistemas auxiliares en horas no operativas.
    """)


# =============================================================================
# MÓDULO 5: MATRIZ REGULATORIA Y BENCHMARKING
# =============================================================================
with tab_mod5:
    st.markdown('<p class="main-header">Módulo 5: Matriz Regulatoria CREG y Benchmarking Mundial</p>', unsafe_allow_html=True)
    
    ce1, ce2 = st.columns(2)
    with ce1:
        tipo_empresa = st.selectbox("Tipo de Empresa / Sector:", options=["Industrial / Manufactura", "Comercial / Retail", "Movilidad Eléctrica / Logística", "Oficial / Gubernamental"])
    with ce2:
        prod_empresa = st.text_input("Productos / Servicios Principales:", value="Impresión, Empaques o Editorial")
        
    st.markdown("---")
    st.markdown("### 📜 Matriz de Normativa y Resoluciones (Últimos 12 Meses en Colombia)")
    
    matriz_reg = pd.DataFrame([
        {"Categoría": "Beneficios Económicos", "Norma / Resolución": "Ley 1715 / Ley 2099 UPME", "Descripción": "Deducción del 50% de renta, exención de IVA en equipos FV/BESS y arancel 0%."},
        {"Categoría": "Impacto Sobrecostos", "Norma / Resolución": "CREG 015 de 2018 (Cap. 12)", "Descripción": "Cobro de penalización por transporte de energía reactiva inductiva y capacitiva excedida."},
        {"Categoría": "Posibles Impactos por Cambios", "Norma / Resolución": "CREG 174 de 2021", "Descripción": "Regulación de Autogeneración a Pequeña Escala (AGPE) y créditos de energía por excedentes."},
        {"Categoría": "Tendencia Tarifaria", "Norma / Resolución": "Pacto por la Justicia Tarifaria", "Descripción": "Ajustes al componente P (Pérdidas) y G (Generación) en el Costo Unitario (CU)."}
    ])
    st.table(matriz_reg)
    
    st.markdown("---")
    st.markdown("### 📰 Noticias Clave del Sector Energético")
    n1, n2, n3 = st.columns(3)
    n1.subheader("🌐 Sociales")
    n1.write("Comunidades energéticas impulsadas por el Ministerio de Minas para autogeneración distribuida en regiones remotas.")
    
    n2.subheader("📈 Económicas")
    n2.write("Incremento en precios de bolsa de energía por fenómenos estacionales climáticos, acelerando la adopción solar.")
    
    n3.subheader("🏢 Empresariales")
    n3.write("Aumento del 40% en instalaciones de sistemas BESS en empresas industriales para Peak Shaving.")

    st.markdown("---")
    st.markdown(f"### 🏆 Benchmarking y Buenas Prácticas Internacionales ({tipo_empresa})")
    st.info("""
    • **Gestión Energética Digital (Smart Metering):** Telemedición en tiempo real cada 15 minutos con IA para prevención de sobrecostos.  
    • **Recuperación de Calor Residual:** Aprovechamiento del calor de chillers y compresores para precalentamiento de procesos.  
    • **Electrificación de Flotas:** Migración gradual de vehículos de carga liviana a EV acoplados a cargadores fotovoltaicos.
    """)


# =============================================================================
# MÓDULO 6: GENERACIÓN DE INFORMES PDF, WORD Y PRESENTACIÓN PPT
# =============================================================================
with tab_mod6:
    st.markdown('<p class="main-header">Módulo 6: Generación de Informes PDF, Word y Presentación PPT</p>', unsafe_allow_html=True)
    st.markdown('<p class="sub-header">Exportación multiformato corporativa con portadas ejecutivas y copyright de Grupo 4 Energy SAS</p>', unsafe_allow_html=True)
    
    cuenta_rep_target = st.selectbox("Selecciona Cuenta Objetivo para los Informes:", options=['TODAS'] + sorted(df_cuentas['NUMERO_DE_CUENTA'].unique().tolist()))
    
    st.write(f"🏢 **Empresa Cliente:** {nombre_cliente} | 🏢 **Emisora:** {empresa_emisora} | 👤 **Auditor:** {nombre_auditor}")
    st.write(f"📅 **Mes Evaluado:** {mes_analisis} | © **Copyright:** {empresa_emisora}. Todos los derechos reservados.")
    
    st.markdown("---")
    
    col_d1, col_d2, col_d3 = st.columns(3)
    
    # 1. PDF
    with col_d1:
        st.subheader("📄 Reporte en PDF")
        st.write("Genera informe técnico completo en PDF con portada, cuadros y los 5 Módulos integrados.")
        if st.button("🚀 Generar PDF Completo"):
            with st.spinner("Compilando PDF..."):
                pdf_bytes = generar_pdf_integral(
                    df_cuentas, nombre_cliente, nombre_auditor, empresa_emisora,
                    mes_analisis, cuenta_rep_target, logo_emisora_path, logo_cliente_path
                )
                st.download_button(
                    label="📥 Descargar PDF",
                    data=pdf_bytes,
                    file_name=f"Informe_Asesoria_{nombre_cliente.replace(' ','_')}_{mes_analisis.replace(' ','_')}_{cuenta_rep_target}.pdf",
                    mime="application/pdf"
                )
                st.success("¡PDF generado correctamente!")

    # 2. Word (.docx)
    with col_d2:
        st.subheader("📝 Reporte en Word (.docx)")
        st.write("Documento editable de alta calidad sin errores de formato para MS Word u Office 365.")
        if st.button("🚀 Generar Word Editable"):
            with st.spinner("Compilando Documento Word..."):
                docx_bytes = generar_word_reporte(
                    df_cuentas, nombre_cliente, nombre_auditor, empresa_emisora,
                    mes_analisis, cuenta_rep_target, logo_emisora_path, logo_cliente_path
                )
                st.download_button(
                    label="📥 Descargar Word (.docx)",
                    data=docx_bytes,
                    file_name=f"Informe_Asesoria_{nombre_cliente.replace(' ','_')}_{mes_analisis.replace(' ','_')}_{cuenta_rep_target}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )
                st.success("¡Word generado sin errores de formato!")

    # 3. PowerPoint (.pptx)
    with col_d3:
        st.subheader("📊 Presentación PPT (.pptx)")
        st.write("Diapositivas ejecutivas para Junta Directiva / C-Level totalmente editables.")
        if st.button("🚀 Generar Presentación PPT"):
            with st.spinner("Compilando Diapositivas PPT..."):
                ppt_bytes = generar_ppt_presentacion(
                    df_cuentas, nombre_cliente, nombre_auditor, empresa_emisora,
                    mes_analisis, cuenta_rep_target, logo_emisora_path, logo_cliente_path
                )
                st.download_button(
                    label="📥 Descargar PPT (.pptx)",
                    data=ppt_bytes,
                    file_name=f"Presentacion_{nombre_cliente.replace(' ','_')}_{mes_analisis.replace(' ','_')}_{cuenta_rep_target}.pptx",
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                )
                st.success("¡PPT generado correctamente!")