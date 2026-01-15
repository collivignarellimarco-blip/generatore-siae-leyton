
import streamlit as st
import pandas as pd
from pypdf import PdfReader, PdfWriter
import io
import zipfile
import os
import glob  # Fondamentale per trovare il manuale automaticamente
from datetime import datetime

# --- 1. CONFIGURAZIONE PAGINA ---
st.set_page_config(page_title="Leyton - SIAE Automation", page_icon="📄", layout="wide")

# --- 2. CSS STYLING (CORRETTO) ---
st.markdown("""
    <style>
    /* Sfondo Generale App */
    .stApp { background-color: #F4F6F9; }

    /* Titoli principali (Blu Leyton) */
    h1, h2, h3 { color: #112e47 !important; font-family: 'Arial', sans-serif; }

    /* --- SIDEBAR (Barra Sinistra) --- */
    [data-testid="stSidebar"] {
        background-color: #112e47; /* Blu Scuro Leyton */
    }
    
    /* Testo generico Sidebar (Bianco) */
    [data-testid="stSidebar"] p, [data-testid="stSidebar"] span, [data-testid="stSidebar"] label, [data-testid="stSidebar"] div {
        color: white !important;
    }

    /* --- FIX DEFINITIVO BOTTONE SIDEBAR --- */
    /* Forza testo BIANCO su sfondo ARANCIONE */
    [data-testid="stSidebar"] .stDownloadButton button {
        background-color: #FF6600 !important; /* Arancione pieno */
        color: white !important;
        border: none;
        font-weight: bold;
    }
    /* Hover Bottone Sidebar (Blu) */
    [data-testid="stSidebar"] .stDownloadButton button:hover {
        background-color: #112e47 !important; /* Blu scuro per interazione */
        color: white !important;
    }

    /* --- CARD STYLE (Box Istruzioni) --- */
    div[data-testid="stMarkdownContainer"] > div.leyton-card {
        background-color: white;
        padding: 30px;
        border-radius: 10px;
        border-top: 5px solid #FF6600; /* Accento Arancione */
        box-shadow: 0 4px 15px rgba(0,0,0,0.05);
        margin-bottom: 25px;
    }

    /* --- BOTTONI PRINCIPALI (Arancioni) --- */
    .stButton>button {
        background-color: #FF6600;
        color: white;
        border: none;
        border-radius: 6px;
        padding: 12px 25px;
        font-weight: bold;
    }
    .stButton>button:hover {
        background-color: #112e47; /* Diventa blu al passaggio */
        color: white;
    }
    
    /* --- UPLOAD AREA --- */
    [data-testid='stFileUploader'] {
        margin-top: 10px;
        border: 2px dashed #FF6600;
        border-radius: 10px;
        padding: 20px;
        background-color: #fffbf9;
    }
    /* Testo scuro dentro il bottone "Browse Files" */
    [data-testid='stFileUploader'] section > button {
        color: #112e47 !important;
    }
    </style>
""", unsafe_allow_html=True)

# --- 3. CONTENUTO SIDEBAR ---
with st.sidebar:
    # LOGO (Correzione width fissa)
    if os.path.exists("logo.png"):
        st.image("logo.png", width=180)
    else:
        st.warning("⚠️ File 'logo.png' mancante.")
    
    st.markdown("<br>", unsafe_allow_html=True)
    
    # MANUALE (LOGICA INTELLIGENTE CON GLOB)
    st.markdown("### 📘 Documentazione")
    
    # Cerca qualsiasi file che finisce con .doc o .docx
    docs_trovati = glob.glob("*.doc*")
    
    if docs_trovati:
        nome_manuale = docs_trovati[0] # Prende il primo trovato
        with open(nome_manuale, "rb") as f:
            st.download_button(
                label="Scarica Manuale Operativo",
                data=f,
                file_name=nome_manuale,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
    else:
        st.info("Manuale non caricato.")

    st.markdown("---")
    st.markdown("<div style='text-align: center; font-size: 12px;'>© 2025 Leyton Italia - IP/IT Team</div>", unsafe_allow_html=True)

# --- 4. PAGINA PRINCIPALE ---
st.title("Generatore Moduli SIAE")

# Controllo Template PDF
if not os.path.exists("template_349.pdf") or not os.path.exists("template_350.pdf"):
    st.error("❌ ERRORE CONFIGURAZIONE: Mancano i file 'template_349.pdf' o 'template_350.pdf'. Caricali nel progetto!")
    st.stop()

# Card Istruzioni
st.markdown("""
<div class="leyton-card">
    <h3>Istruzioni</h3>
    <ol>
        <li>Carica il file <b>Excel Compilato</b>.</li>
        <li>Il sistema userà automaticamente i template PDF caricati.</li>
        <li>Clicca su <b>GENERA DOCUMENTI</b>.</li>
    </ol>
</div>
""", unsafe_allow_html=True)

# Upload File
excel_file = st.file_uploader("📥 Trascina qui il file Excel", type=["xlsx"])

# --- 5. LOGICA DI ELABORAZIONE ---
if excel_file:
    if st.button("🚀 GENERA DOCUMENTI PDF"):
        zip_buffer = io.BytesIO()
        files_n = 0
        try:
            with st.spinner('⚙️ Elaborazione in corso...'):
                # Lettura Smart dell'Excel
                df_raw = pd.read_excel(excel_file, header=None)
                riga_header = 0
                for idx, row in df_raw.iterrows():
                    if "Software" in str(row.values) and "Titolo" not in str(row.values):
                        riga_header = idx; break
                
                tipo_globale = "350" if any("350" in str(x) for x in df_raw.iloc[0].values) else "349"
                
                excel_file.seek(0)
                df = pd.read_excel(excel_file, header=riga_header)
                cols = [c for c in df.columns if "Software" in str(c) or "Opera" in str(c)]
                if not cols: cols = df.columns[2:]
                key_col = df.columns[0]

                # Creazione ZIP
                with zipfile.ZipFile(zip_buffer, "w") as zf:
                    for i, col in enumerate(cols):
                        # Recupero Titolo
                        titolo = ""
                        r_tit = df[df[key_col].isin(['Titolo_Software', 'Titolo_Opera'])]
                        if not r_tit.empty:
                            val = str(r_tit.iloc[0][col]).strip()
                            if val and val.lower() != "nan": titolo = val
                        if not titolo: continue

                        # Recupero Tipo Modulo
                        tipo = tipo_globale
                        r_mod = df[df[key_col].astype(str).str.contains("Modulo", case=False, na=False)]
                        if not r_mod.empty and "350" in str(r_mod.iloc[0][col]): tipo = "350"

                        # Selezione PDF
                        pdf_target = "template_350.pdf" if tipo == "350" else "template_349.pdf"
                        reader = PdfReader(pdf_target)
                        writer = PdfWriter()
                        writer.append(reader)
                        mappa = {k.lower(): k for k in reader.get_form_text_fields().keys()}
                        data_out = {}

                        # Regole Fisse
                        if tipo == "350":
                            for k in ['x_associato_siae_no', 'x_deposito', 'x_ruolo_autore', 'x_ruolo_legale_rappr']:
                                if k in mappa: data_out[mappa[k]] = "X"
                        elif tipo == "349":
                            if 'x_legale_rappresentante' in mappa: data_out[mappa['x_legale_rappresentante']] = "X"

                        # Titolo + Release
                        r_rel = df[df[key_col] == 'Ultima_Release']
                        if not r_rel.empty:
                            vr = str(r_rel.iloc[0][col]).strip()
                            if vr and vr.lower() != "nan": titolo += f" ({vr})"
                        kt = 'titolo_software' if tipo == '349' else 'titolo_opera'
                        if kt in mappa: data_out[mappa[kt]] = titolo

                        # Compilazione Campi
                        for idx, row in df.iterrows():
                            k_raw = row[key_col]
                            v_raw = row[col]
                            if pd.notna(k_raw):
                                k_low = str(k_raw).strip().lower()
                                if k_low in mappa and pd.notna(v_raw):
                                    val_str = str(v_raw).strip()
                                    
                                    # Fix Date
                                    if "data" in k_low or "nascita" in k_low:
                                        try: dt = pd.to_datetime(val_str, dayfirst=True); val_str = dt.strftime("%d/%m/%Y")
                                        except: pass
                                    
                                    # Fix Vari
                                    val_clean = val_str.replace(" 00:00:00", "")
                                    if "email" in k_low: val_clean += "  ;  leyton_ip@leyton.com"
                                    if "prov" in k_low and "pubblicazione" in k_low: val_clean = f"({val_clean})"
                                    if "cap" in k_low: val_clean = val_clean.replace(" ", "")

                                    data_out[mappa[k_low]] = val_clean

                        for p in writer.pages: writer.update_page_form_field_values(p, data_out)
                        pdf_bytes = io.BytesIO()
                        writer.write(pdf_bytes)
                        nome_f = f"Mod_{tipo}_{str(titolo)[:20].replace(' ','_')}_ID{i+1}.pdf"
                        zf.writestr(nome_f, pdf_bytes.getvalue())
                        files_n += 1

            # Download Finale
            if files_n > 0:
                st.success(f"✅ Generati {files_n} documenti!")
                st.download_button("📥 SCARICA ZIP", zip_buffer.getvalue(), "Output_SIAE.zip", "application/zip")
            else:
                st.warning("⚠️ Nessun dato trovato nell'Excel.")

        except Exception as e:
            st.error(f"Errore Tecnico: {e}")
