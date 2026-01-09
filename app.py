import streamlit as st
from docx import Document
from docx.shared import Inches
import datetime
import io
import os

# Configuração da página
st.set_page_config(page_title="Gerador de Relatório Veicular - 4 Fotos", layout="wide")

def generate_report(data, photos_dict):
    doc = Document()
    doc.add_heading('Relatório Fotográfico - Checklist Veicular Quinzenal', 0)
    
    # Info Veículo
    doc.add_heading('Informações do Veículo', level=1)
    table = doc.add_table(rows=1, cols=2)
    table.style = 'Table Grid'
    
    info_items = [
        ('Filial/Localização', data['filial']),
        ('Data do Relatório', data['data'].strftime('%d/%m/%Y')),
        ('Responsável pelo Envio', data['responsavel']),
        ('Placa do Veículo', data['placa']),
        ('Modelo do Veículo', data['modelo']),
        ('Quilometragem Atual', data['km'])
    ]
    
    for item, detail in info_items:
        row_cells = table.add_row().cells
        row_cells[0].text = item
        row_cells[1].text = str(detail)

    # Checklist
    doc.add_heading('Checklist de Itens e Evidências Fotográficas', level=1)
    
    sections = {
        "1. Condição Externa": ["Lataria Geral", "Para-brisa e Vidros", "Retrovisores", "Pneus", "Limpeza Externa"],
        "2. Iluminação e Sinalização": ["Faróis", "Lanternas Traseiras e Freio", "Luzes de Direção (Pisca)", "Luz de Ré"],
        "3. Interior e Segurança": ["Bancos e Estofamento", "Cintos de Segurança", "Painel e Instrumentos", "Limpeza Interna", "Extintor de Incêndio", "Triângulo de Segurança", "Kit de Primeiros Socorros"],
        "4. Equipamentos Específicos": ["Plataforma", "Cesto Aéreo", "Guindaste", "Equipamento de Pintura"]
    }

    for section_title, items in sections.items():
        doc.add_heading(section_title, level=2)
        table = doc.add_table(rows=1, cols=4)
        table.style = 'Table Grid'
        hdr_cells = table.rows[0].cells
        hdr_cells[0].text = 'Item'; hdr_cells[1].text = 'Estado'; hdr_cells[2].text = 'Observações'; hdr_cells[3].text = 'Evidências (4 fotos)'
        
        for item in items:
            row_cells = table.add_row().cells
            row_cells[0].text = item
            row_cells[1].text = data['checklist'][item]['status']
            row_cells[2].text = data['checklist'][item]['obs']
            
            cell_photo = row_cells[3]
            paragraph = cell_photo.paragraphs[0]
            
            item_photos = photos_dict.get(item, [])
            for photo in item_photos:
                if photo is not None:
                    try:
                        run = paragraph.add_run()
                        img_stream = io.BytesIO(photo.getvalue())
                        run.add_picture(img_stream, width=Inches(1.1))
                        run.add_text(" ")
                    except Exception:
                        continue

    # Ações Necessárias
    doc.add_heading('Ações Necessárias', level=1)
    table_acoes = doc.add_table(rows=1, cols=3)
    table_acoes.style = 'Table Grid'
    hdr = table_acoes.rows[0].cells
    hdr[0].text = 'Item'; hdr[1].text = 'Ação'; hdr[2].text = 'Prazo'
    
    for acao in data['acoes']:
        row = table_acoes.add_row().cells
        row[0].text = acao['item']; row[1].text = acao['acao']; row[2].text = acao['prazo']

    doc.add_paragraph(f"\nPróximo Envio: {data['proximo_envio']}")
    
    doc_io = io.BytesIO()
    doc.save(doc_io)
    doc_io.seek(0)
    return doc_io

# Interface
st.title("📸 Checklist Veicular - 4 Fotos por Item")

# Inicializar estado para o relatório
if 'report_data' not in st.session_state:
    st.session_state.report_data = None
if 'report_filename' not in st.session_state:
    st.session_state.report_filename = ""

with st.form("main_form"):
    c1, c2 = st.columns(2)
    filial = c1.text_input("Filial", "AM CONSÓRCIO - SALVADOR")
    data_rel = c1.date_input("Data", datetime.date.today())
    responsavel = c1.text_input("Responsável")
    placa = c2.text_input("Placa")
    modelo = c2.text_input("Modelo")
    km = c2.text_input("KM")

    items_list = [
        "Lataria Geral", "Para-brisa e Vidros", "Retrovisores", "Pneus", "Limpeza Externa",
        "Faróis", "Lanternas Traseiras e Freio", "Luzes de Direção (Pisca)", "Luz de Ré",
        "Bancos e Estofamento", "Cintos de Segurança", "Painel e Instrumentos", 
        "Limpeza Interna", "Extintor de Incêndio", "Triângulo de Segurança", 
        "Kit de Primeiros Socorros", "Plataforma", "Cesto Aéreo", "Guindaste", "Equipamento de Pintura"
    ]

    checklist_data = {}
    photos_data = {}

    for item in items_list:
        with st.expander(f"⚙️ {item}"):
            col_s, col_o = st.columns([1, 3])
            status = col_s.selectbox("Estado", ["OK", "Não OK", "N/C"], key=f"st_{item}")
            obs = col_o.text_input("Observação", key=f"obs_{item}")
            
            st.write("Fotos (máx 4):")
            p_cols = st.columns(4)
            item_photos = []
            for i in range(4):
                p = p_cols[i].file_uploader(f"Foto {i+1}", type=["jpg", "png", "jpeg"], key=f"p{i}_{item}", label_visibility="collapsed")
                item_photos.append(p)
            
            checklist_data[item] = {"status": status, "obs": obs}
            photos_data[item] = item_photos

    st.subheader("Ações Necessárias")
    acoes = []
    for i in range(2):
        ca1, ca2, ca3 = st.columns(3)
        it = ca1.text_input(f"Item {i+1}", key=f"it_{i}")
        ac = ca2.text_input(f"Ação {i+1}", key=f"ac_{i}")
        pr = ca3.text_input(f"Prazo {i+1}", key=f"pr_{i}")
        if it: acoes.append({"item": it, "acao": ac, "prazo": pr})

    proximo = st.text_input("Próximo Envio", "Em 15 dias")
    
    submit = st.form_submit_button("Gerar Relatório")
    if submit:
        data = {
            "filial": filial, "data": data_rel, "responsavel": responsavel,
            "placa": placa, "modelo": modelo, "km": km,
            "checklist": checklist_data, "acoes": acoes, "proximo_envio": proximo
        }
        st.session_state.report_data = generate_report(data, photos_data)
        st.session_state.report_filename = f"Relatorio_{placa}_{datetime.datetime.now().strftime('%H%M%S')}.docx"

# Botão de download fora do formulário
if st.session_state.report_data:
    st.success("✅ Relatório gerado com sucesso!")
    st.download_button(
        label="📥 Baixar Relatório Word",
        data=st.session_state.report_data,
        file_name=st.session_state.report_filename,
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )
