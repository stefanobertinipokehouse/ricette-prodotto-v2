import streamlit as st
import pandas as pd
from datetime import datetime
from streamlit_gsheets import GSheetsConnection
import ast
import io

# Proviamo a importare la libreria per i PowerPoint
try:
    from pptx import Presentation
    PPTX_READY = True
except ImportError:
    PPTX_READY = False

# 1. Configurazione pagina
st.set_page_config(page_title="Tool ricette Team Prodotto", layout="wide")

# ==========================================
# LA STANZA SEGRETA (PASSWORD)
# ==========================================
with st.sidebar:
    try:
        st.image("PHLOGO_classicshadow.png", width=100)
    except:
        st.markdown("<h1>🍣</h1>", unsafe_allow_html=True)
        
    st.markdown("### 🔐 Area Sviluppatori")
    password_input = st.text_input("Inserisci la password per sbloccare le funzioni avanzate:", type="password")
    
    # LA TUA PASSWORD È QUI SOTTO: Cambiala se vuoi!
    if password_input == "Poke2026":
        st.success("Accesso sbloccato!")
        is_admin = True
    else:
        is_admin = False

# Banner Poke House in cima
try:
    st.image("PHLOGO_horizontal_classicshadow.png", width=350)
except:
    pass 

st.title("🍣 Tool ricette Team Prodotto")
st.markdown("🎯 Lo scopo di questo tool è supportare il team nella creazione di nuove ricette, fungendo da raccoglitore strutturato (repository) per tutte le informazioni operative.")

# 2. Connessione a Google Sheets
conn = st.connection("gsheets", type=GSheetsConnection)

lista_nazioni = [
    "🇮🇹 Italia", "🇬🇧 UK", "🇺🇸 USA", "🇷🇴 Romania", "🇦🇹 Austria", 
    "🇵🇹 Portogallo", "🇪🇸 Spagna", "🇧🇪 Belgio", "🇫🇷 Francia", "🇳🇱 Olanda"
]

tab_inserimento, tab_database = st.tabs(["➕ INPUT RICETTA", "🗄️ ARCHIVIO RICETTE"])

# ==========================================
# SCHEDA 1: INSERIMENTO SOP
# ==========================================
with tab_inserimento:
    
    st.header("1. Dettagli generali ricetta")
    r1c1, r1c2, r1c3 = st.columns(3)
    with r1c1:
        nome_ricetta = st.text_input("Nome Prodotto (es. Melanzane al Miso)*")
    with r1c2:
        country = st.selectbox("Country", lista_nazioni)
    with r1c3:
        categoria = st.selectbox("Categoria", ["Base", "Proteina", "Green", "Crispy", "Sides", "Salad bowl", "Poke bowl", "Altro"])
        
    r2c1, r2c2, r2c3 = st.columns([2, 1, 1])
    with r2c1:
        batch_size = st.multiselect("Formati Batch (Seleziona uno o più)*", ["250 g", "500 g", "1 kg"])
    with r2c2:
        shelf_life_val = st.number_input("Shelf-life", min_value=1, step=1, value=4)
    with r2c3:
        shelf_life_unit = st.selectbox("Unità", ["ore", "giorni", "mesi"])

    st.markdown("---")
    st.header("2. Modalità di cottura")
    
    attrezzatura_prep = st.selectbox("Dispositivi di cottura", ["Forno UNOX", "Piastra a induzione", "Air Fryer", "La ricetta non prevede cottura"])
    dati_cottura = {"macchinario": attrezzatura_prep}
    
    if attrezzatura_prep != "La ricetta non prevede cottura":
        if attrezzatura_prep == "Forno UNOX":
            r_cottura2_c1, r_cottura2_c2 = st.columns(2)
            with r_cottura2_c1:
                gradi = st.number_input("Gradi (°C)", value=260, min_value=0, max_value=300, step=5)
            with r_cottura2_c2:
                programma_unox = st.selectbox("Programma", ["Steam", "Roast"])
                
            r_cottura3_c1, r_cottura3_c2, r_cottura3_c3 = st.columns(3)
            with r_cottura3_c1:
                min_u = st.number_input("Minuti", key="u_m", min_value=0, value=5)
            with r_cottura3_c2:
                sec_u = st.number_input("Secondi", key="u_s", min_value=0, max_value=59)
            with r_cottura3_c3:
                vapore = st.selectbox("Vapore", ["0%", "20%", "40%", "60%", "80%", "100%"])
                
            dati_cottura.update({"impostazioni": f"{gradi}°C | Prog: {programma_unox} | {min_u}m e {sec_u}s, Vapore {vapore}"})
        
        elif attrezzatura_prep == "Piastra a induzione":
            r_cottura2_c1, _ = st.columns(2)
            with r_cottura2_c1:
                potenza = st.number_input("Potenza (W)", value=1500, step=100)
                
            r_cottura3_c1, r_cottura3_c2 = st.columns(2)
            with r_cottura3_c1:
                min_p = st.number_input("Minuti", key="p_m", min_value=0, value=9)
            with r_cottura3_c2:
                sec_p = st.number_input("Secondi", key="p_s", min_value=0, max_value=59)
                
            dati_cottura.update({"impostazioni": f"Potenza {potenza}W, {min_p}m e {sec_p}s"})
        
        elif attrezzatura_prep == "Air Fryer":
            r_cottura2_c1, _ = st.columns(2)
            with r_cottura2_c1:
                mod = st.selectbox("Modalità", ["max crisp 240°", "Roast 190°", "reheat 170°"])
                
            r_cottura3_c1, r_cottura3_c2 = st.columns(2)
            with r_cottura3_c1:
                min_a = st.number_input("Minuti", key="a_m", min_value=0)
            with r_cottura3_c2:
                sec_a = st.number_input("Secondi", key="a_s", min_value=0, max_value=59)
                
            dati_cottura.update({"impostazioni": f"{mod}, {min_a}m e {sec_a}s"})
    else:
        dati_cottura.update({"impostazioni": "Nessuna cottura"})

    st.markdown("---")
    st.header("3. Attrezzature e Stoccaggio")
    
    options_cottura = []
    if attrezzatura_prep == "Forno UNOX":
        options_cottura = ["Black Tray", "Net Tray"]
    elif attrezzatura_prep == "Piastra a induzione":
        options_cottura = ["Padella", "Pentola"]
    elif attrezzatura_prep == "Air Fryer":
        options_cottura = ["Carta siliconata", "Cestello in silicone"]
    
    r_att1_c1, r_att1_c2 = st.columns(2)
    with r_att1_c1:
        if attrezzatura_prep != "La ricetta non prevede cottura":
            teglie_padelle = st.multiselect("Equipments per la cottura", options_cottura)
        else:
            teglie_padelle = [] 
    with r_att1_c2:
        strumenti = st.multiselect("Equipments necessari", [
            "Tagliere Verde", "Tagliere Rosso", "Tagliere bianco", "Tagliere blu", 
            "Coltello Santoku", "Coltello piccolo (manico verde e rosso)", 
            "Bowl in acciaio", "Colino", "Termometro", "Cucchiaio/Spatola"
        ])
    
    r_att2_c1, r_att2_c2 = st.columns(2)
    with r_att2_c1:
        dpi = st.multiselect("DPI Richiesti", ["Guanti Anticalore", "Guanto Anti-taglio", "Nessuno"])
    with r_att2_c2:
        stoccaggio = st.selectbox("Stoccaggio / Destinazione", ["WARM 80 gradi", "Frigo 0-4°C", "Abbattitore"])
        
    r_att3_c1, r_att3_c2 = st.columns(2)
    with r_att3_c1:
        contenitore_linea = st.selectbox("Contenitore in Linea", ["GN 1/9", "GN 1/6", "GN 1/4", "GN 1/3", "GN 1/2", "GN 1/1", "Busta sottovuoto"])
    with r_att3_c2:
        equipment_linea = st.multiselect("Equipment per la linea", [
            "Pinza Insalata", "Pinza", "scoop 1/8", "scoop 1/20", "scoop 1/36", "scoop 1/50", "teaspoon"
        ])

    st.markdown("---")
    st.header("4. Ingredienti e Grammature")
    
    if not batch_size:
        st.warning("⚠️ Seleziona almeno un 'Formato Batch' nella Sezione 1 per far apparire la tabella degli ingredienti.")
        ing_editati = pd.DataFrame()
    else:
        st.markdown("Inserisci le quantità associate ai batch selezionati.")
        
        color_map = {
            "250 g": "🟢 250 g",
            "500 g": "🟡 500 g",
            "1 kg": "🔴 1 kg"
        }
        
        colonne_base = ["Ingrediente"]
        colonne_dinamiche = [f"Q.tà {color_map[b]}" for b in batch_size]
        colonne_finali = colonne_base + colonne_dinamiche + ["U.M."]
        
        if 'df_ing' not in st.session_state or list(st.session_state.df_ing.columns) != colonne_finali:
            st.session_state.df_ing = pd.DataFrame(columns=colonne_finali)
            
        col_config = {
            "Ingrediente": st.column_config.TextColumn("Materia Prima", required=True),
            "U.M.": st.column_config.SelectboxColumn("Unità", options=["g", "kg", "ml", "L", "pz", "busta"])
        }
        for col in colonne_dinamiche:
            col_config[col] = st.column_config.NumberColumn(col, min_value=0.0, format="%.2f")

        ing_editati = st.data_editor(
            st.session_state.df_ing, 
            num_rows="dynamic", 
            use_container_width=True,
            column_config=col_config
        )

    st.markdown("---")
    st.header("5. Procedimento")
    st.markdown("Costruisci la procedura aggiungendo i blocchi nell'ordine corretto.")

    if 'workflow_blocks' not in st.session_state:
        st.session_state.workflow_blocks = []

    c_block, c_add = st.columns([3, 1])
    new_block_type = c_block.selectbox("Scegli il tipo di azione da aggiungere:", [
        "🔪 Preparazione a crudo",
        "🥣 Condimento",
        "🔥 Azione in Cottura",
        "❄️ Abbattitore / Raffreddamento", 
        "🌡️ Qualità e Sicurezza",
        "📦 Ambiente di Stoccaggio",
        "⚠️ Alert / Nota"
    ])

    if c_add.button("➕ Aggiungi Blocco"):
        st.session_state.workflow_blocks.append({
            "id": datetime.now().strftime("%H%M%S%f"),
            "type": new_block_type
        })
        st.rerun()

    procedimento_compilato = ""

    for i, block in enumerate(st.session_state.workflow_blocks):
        with st.container():
            col_titolo, col_del = st.columns([9, 1])
            col_titolo.markdown(f"**Step {i+1} | {block['type']}**")
            
            if col_del.button("❌", key=f"del_{block['id']}"):
                st.session_state.workflow_blocks.pop(i)
                st.rerun()

            b_col1, b_col2 = st.columns(2)
            step_text = ""

            if block['type'] == "🔪 Preparazione a crudo":
                act = b_col1.selectbox("Azione", ["Lavare", "Tagliare", "Pelare", "Scolare", "Aprire", "Altro"], key=f"act_{block['id']}")
                det = b_col2.text_input("Dettagli (es. 'a cubetti', 'sotto acqua')", key=f"det_{block['id']}")
                step_text = f"{act} {det}".strip()

            elif block['type'] == "🥣 Condimento":
                act = b_col1.text_input("Ingredienti da aggiungere", key=f"act_{block['id']}")
                det = b_col2.number_input("N° di mescolate", min_value=0, key=f"det_{block['id']}")
                step_text = f"Aggiungere {act} e mescolare {det} volte." if det > 0 else f"Aggiungere {act}."

            elif block['type'] == "🔥 Azione in Cottura":
                act = b_col1.selectbox("Momento", ["A inizio cottura", "A fine cottura", "Ogni minuto", "Ogni due minuti"], key=f"act_{block['id']}")
                det = b_col2.text_input("Azione (es. 'girare', 'inserire teglia')", key=f"det_{block['id']}")
                step_text = f"[{act}] {det}"
                
            elif block['type'] == "❄️ Abbattitore / Raffreddamento":
                act = b_col1.selectbox("Temperatura Target", ["0-4 °C", "-18 °C", "Temperatura ambiente"], key=f"act_{block['id']}")
                det = b_col2.text_input("Tempo/Condizione", key=f"det_{block['id']}")
                step_text = f"Trasferire in abbattitore fino al raggiungimento di {act} ({det})." if det else f"Trasferire in abbattitore fino al raggiungimento di {act}."

            elif block['type'] == "🌡️ Qualità e Sicurezza":
                act = b_col1.selectbox("Check", ["Controllo Temperatura (> 63°C)", "Controllo Visivo/Tattile"], key=f"act_{block['id']}")
                step_text = f"Controllo Sicurezza: {act}. Registrare il dato nel modulo."

            elif block['type'] == "📦 Ambiente di Stoccaggio":
                act = b_col1.text_input("Etichetta da applicare", key=f"act_{block['id']}")
                det = b_col2.selectbox("Destinazione", ["Frigo 0-4°C", "Warm 80°C", "Abbattitore"], key=f"det_{block['id']}")
                step_text = f"Trasferire in contenitore, etichettare con '{act}' e stoccare in {det}."

            elif block['type'] == "⚠️ Alert / Nota":
                act = b_col1.text_input("Testo dell'Alert", key=f"act_{block['id']}")
                step_text = f"⚠️ IMPORTANTE: {act}"

            st.caption(f"📝 *Frase autogenerata per la SOP:* {step_text}")
            procedimento_compilato += f"{i+1}. {step_text}\n\n"
            st.markdown("---")

    if not st.session_state.workflow_blocks:
        st.info("Nessun passaggio aggiunto. Usa il menu a tendina qui sopra per costruire la tua SOP a blocchi!")


    if st.button("💾 Salva SOP in Google Sheets", type="primary"):
        if not nome_ricetta or not batch_size:
            st.error("⚠️ Compila i campi obbligatori (Nome Ricetta e Formati Batch) prima di salvare!")
        elif ing_editati.empty:
            st.error("⚠️ Inserisci almeno un ingrediente nella tabella!")
        elif not procedimento_compilato.strip():
            st.error("⚠️ Aggiungi almeno un passaggio nel Costruttore a Blocchi prima di salvare!")
        else:
            nuova_ricetta = pd.DataFrame([{
                "ID": datetime.now().strftime("%Y%m%d%H%M%S"),
                "Data": datetime.now().strftime("%d/%m/%Y %H:%M"),
                "Nome Prodotto": nome_ricetta,
                "Country": country,
                "Categoria": categoria,
                "Batch Supportati": ", ".join(batch_size),
                "Shelf-life": f"{shelf_life_val} {shelf_life_unit}",
                "Modalità Cottura": f"{dati_cottura['macchinario']} - {dati_cottura['impostazioni']}",
                "Equipments Prep e Cottura": ", ".join(teglie_padelle + strumenti),
                "Equipment Linea": ", ".join(equipment_linea),
                "DPI": ", ".join(dpi),
                "Stoccaggio": f"{contenitore_linea} in {stoccaggio}",
                "Ingredienti": str(ing_editati.to_dict(orient="records")), 
                "Procedimento": procedimento_compilato
            }])
            
            try:
                dati_esistenti = conn.read(ttl=0).dropna(how="all")
                
                if dati_esistenti.empty or "ID" not in dati_esistenti.columns:
                    dati_aggiornati = nuova_ricetta
                else:
                    dati_aggiornati = pd.concat([dati_esistenti, nuova_ricetta], ignore_index=True)
                
                conn.update(data=dati_aggiornati)
                st.success(f"✅ SOP per '{nome_ricetta}' salvata con successo su Google Sheets!")
                
                st.session_state.workflow_blocks = []
                st.balloons()
            except Exception as e:
                st.error(f"Errore di salvataggio su Google Sheets: {e}")

# ==========================================
# SCHEDA 2: DATABASE E CANCELLAZIONE
# ==========================================
with tab_database:
    st.header("🗂️ Archivio Ricette in Cloud")
    
    try:
        dati_salvati = conn.read(ttl=0).dropna(how="all")
        
        if not dati_salvati.empty and "ID" in dati_salvati.columns:
            
            st.subheader("🔍 Ricerca e Filtra")
            col_f1, col_f2, col_f3 = st.columns(3)
            
            with col_f1:
                search_term = st.text_input("Cerca ricetta per nome...")
            
            with col_f2:
                paesi_disponibili = ["Tutti i paesi"] + lista_nazioni
                country_selezionato = st.selectbox("Filtra per Country:", paesi_disponibili)
            
            with col_f3:
                categorie_disponibili = ["Tutte le categorie"] + sorted(dati_salvati["Categoria"].dropna().unique().tolist())
                categoria_selezionata = st.selectbox("Filtra per Categoria:", categorie_disponibili)
            
            df_filtrato = dati_salvati.copy()
            if search_term:
                df_filtrato = df_filtrato[df_filtrato["Nome Prodotto"].str.contains(search_term, case=False, na=False)]
            if country_selezionato != "Tutti i paesi":
                df_filtrato = df_filtrato[df_filtrato["Country"] == country_selezionato]
            if categoria_selezionata != "Tutte le categorie":
                df_filtrato = df_filtrato[df_filtrato["Categoria"] == categoria_selezionata]
            
            st.markdown("---")
            
            if df_filtrato.empty:
                st.warning("Nessuna ricetta trovata con questi filtri. Prova a cambiare i parametri di ricerca.")
            else:
                st.subheader(f"📑 Elenco Ricette Trovate ({len(df_filtrato)})")
                st.info("💡 Spunta la casella a sinistra della riga per visionare la scheda dettagliata della ricetta!")
                
                tabella_riassunto = df_filtrato[["Nome Prodotto", "Country", "Categoria", "Modalità Cottura", "Data"]].copy()
                
                selezione = st.dataframe(
                    tabella_riassunto, 
                    use_container_width=True, 
                    hide_index=True,
                    on_select="rerun",           
                    selection_mode="single-row"  
                )
                
                righe_selezionate = selezione.selection.rows
                
                if len(righe_selezionate) > 0:
                    indice_riga = righe_selezionate[0]
                    row_data = df_filtrato.iloc[indice_riga]
                    id_selezionato = row_data["ID"]
                    
                    st.markdown("---")
                    st.subheader(f"📖 Scheda SOP: {row_data.get('Nome Prodotto', '')}")
                    
                    c1, c2, c3, c4 = st.columns(4)
                    c1.metric("Country", row_data.get("Country", "N/A"))
                    c2.metric("Categoria", row_data.get("Categoria", "N/A"))
                    c3.metric("Batch Supportati", row_data.get("Batch Supportati", "N/A"))
                    c4.metric("Shelf-life", row_data.get("Shelf-life", "N/A"))
                    
                    st.markdown("<br>", unsafe_allow_html=True)
                    
                    col_info1, col_info2 = st.columns(2)
                    with col_info1:
                        st.markdown(f"**🔥 Modalità Cottura:**<br>{row_data.get('Modalità Cottura', 'N/A')}", unsafe_allow_html=True)
                        st.markdown(f"**🔪 Equipments Prep/Cottura:**<br>{row_data.get('Equipments Prep e Cottura', 'N/A')}", unsafe_allow_html=True)
                        st.markdown(f"**🥄 Equipment Linea:**<br>{row_data.get('Equipment Linea', 'N/A')}", unsafe_allow_html=True)
                    with col_info2:
                        st.markdown(f"**🧤 DPI Richiesti:**<br>{row_data.get('DPI', 'N/A')}", unsafe_allow_html=True)
                        st.markdown(f"**📦 Stoccaggio:**<br>{row_data.get('Stoccaggio', 'N/A')}", unsafe_allow_html=True)
                    
                    st.markdown("<br>", unsafe_allow_html=True)
                    
                    st.markdown("#### 🛒 Ingredienti")
                    ing_list = []
                    try:
                        ing_list = ast.literal_eval(row_data.get("Ingredienti", "[]"))
                        if ing_list:
                            st.dataframe(pd.DataFrame(ing_list), use_container_width=True)
                        else:
                            st.info("Nessun ingrediente registrato.")
                    except:
                        st.write(row_data.get("Ingredienti", ""))
                    
                    st.markdown("#### 📋 Procedimento Operativo")
                    st.info(row_data.get("Procedimento", "Nessun procedimento inserito."))
                    
                    st.markdown("---")
                    
                    # ==========================================
                    # GENERAZIONE PPTX (SOLO SE LA PASSWORD È INSERITA)
                    # ==========================================
                    if is_admin:
                        st.markdown("### 📥 Esportazione Documento")
                        if PPTX_READY:
                            try:
                                # Dizionario di sostituzione
                                replacements = {
                                    "{{MACCHINARIO}}": str(row_data.get('Modalità Cottura', '')).split(" - ")[0],
                                    "{{NOME_PRODOTTO}}": str(row_data.get('Nome Prodotto', '')),
                                    "{{BATCH}}": str(row_data.get('Batch Supportati', '')),
                                    "{{SHELF_LIFE}}": str(row_data.get('Shelf-life', '')),
                                    "{{IMPOSTAZIONI_COTTURA}}": str(row_data.get('Modalità Cottura', '')),
                                    "{{EQUIPMENT}}": str(row_data.get('Equipments Prep e Cottura', '')) + ", " + str(row_data.get('Equipment Linea', '')),
                                    "{{DPI_RICHIESTI}}": str(row_data.get('DPI', '')),
                                    "{{TIPO_STOCCAGGIO}}": str(row_data.get('Stoccaggio', '')),
                                    "{{PROCEDIMENTO_COMPLETO}}": str(row_data.get('Procedimento', '')),
                                    "{{ACTIVE_TIME}}": "N/A",
                                    "{{PASSIVE_TIME}}": "N/A"
                                }
                                
                                # Svuota i tag ingredienti di default
                                for j in range(1, 7):
                                    replacements[f"{{{{ING_{j}}}}}"] = ""
                                    replacements[f"{{{{Q1_{j}}}}}"] = ""
                                    replacements[f"{{{{Q2_{j}}}}}"] = ""

                                # Inserisce gli ingredienti reali
                                if ing_list:
                                    keys = list(ing_list[0].keys())
                                    q_keys = [k for k in keys if "Q.tà" in k]
                                    
                                    for idx, ing in enumerate(ing_list[:6]): 
                                        replacements[f"{{{{ING_{idx+1}}}}}"] = str(ing.get("Ingrediente", ""))
                                        if len(q_keys) > 0:
                                            replacements[f"{{{{Q1_{idx+1}}}}}"] = str(ing.get(q_keys[0], "")) + " " + str(ing.get("U.M.", ""))
                                        if len(q_keys) > 1:
                                            replacements[f"{{{{Q2_{idx+1}}}}}"] = str(ing.get(q_keys[1], "")) + " " + str(ing.get("U.M.", ""))

                                # Apre il template e fa la sostituzione
                                prs = Presentation("template_sop.pptx")
                                for slide in prs.slides:
                                    for shape in slide.shapes:
                                        if shape.has_text_frame:
                                            for paragraph in shape.text_frame.paragraphs:
                                                for key, val in replacements.items():
                                                    if key in paragraph.text:
                                                        paragraph.text = paragraph.text.replace(key, str(val))
                                
                                # Salva in memoria per il download
                                pptx_io = io.BytesIO()
                                prs.save(pptx_io)
                                pptx_io.seek(0)
                                
                                st.download_button(
                                    label="🪄 Scarica SOP in PowerPoint",
                                    data=pptx_io,
                                    file_name=f"SOP_{row_data.get('Nome Prodotto', 'Ricetta')}.pptx",
                                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                                    type="primary"
                                )
                            except FileNotFoundError:
                                st.error("⚠️ File 'template_sop.pptx' non trovato. Assicurati di averlo caricato nella stessa cartella dell'app!")
                            except Exception as e:
                                st.error(f"Errore nella generazione del PPTX: {e}")
                        else:
                            st.error("Libreria python-pptx non installata. Aggiungila a requirements.txt")
                    
                    st.markdown("---")
                    
                    with st.expander("🚨 Zona Pericolo: Elimina questa SOP"):
                        st.warning("Attenzione: l'eliminazione è irreversibile e rimuoverà la ricetta da Google Sheets.")
                        conferma = st.checkbox("Confermo di voler eliminare questa ricetta")
                        
                        if conferma:
                            if st.button("🗑️ Procedi con l'eliminazione", type="primary"):
                                db_aggiornato = dati_salvati[dati_salvati["ID"].astype(str) != str(id_selezionato)]
                                conn.update(data=db_aggiornato)
                                st.success("✅ SOP eliminata con successo dal cloud!")
                                st.rerun()

        else:
            st.info("L'archivio su Google Sheets è vuoto. Vai nella prima scheda e salva la tua prima SOP!")
            
    except Exception as e:
        st.error(f"⚠️ Errore di lettura dal foglio. Dettaglio tecnico: {e}")