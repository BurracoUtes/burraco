import streamlit as st
import pandas as pd
import classifica_burraco as cb

st.set_page_config(
    page_title="Burraco Utes Italiano - Classifica e dettaglio degli scores",
    page_icon="🃏",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# Stile CSS ottimizzato per smartphone (titolo compatto e podio slim)
st.markdown("""
    <style>
    .stApp { background-color: #fbf7ec; }
    .block-container { padding-top: 1.5rem; padding-bottom: 2rem; }
    .titolo-app {
        color: #0f4c2a;
        font-size: 1.35rem;
        font-weight: 800;
        line-height: 1.2;
        margin-bottom: 0.2rem;
    }
    .sottotitolo-app {
        color: #6b7280;
        font-size: 0.85rem;
        margin-bottom: 1rem;
    }
    .podio-riga {
        display: flex;
        align-items: center;
        justify-content: space-between;
        padding: 6px 12px;
        border-radius: 8px;
        margin-bottom: 5px;
        font-size: 0.9rem;
        color: #1f2937;
    }
    .podio-1 { background-color: #fff0b3; border-left: 5px solid #e0b84a; font-weight: 700; }
    .podio-2 { background-color: #e8ebef; border-left: 5px solid #9ca3af; font-weight: 600; }
    .podio-3 { background-color: #f5dcc6; border-left: 5px solid #c98b5a; font-weight: 600; }
    .podio-vp {
        background-color: rgba(255, 255, 255, 0.7);
        padding: 2px 8px;
        border-radius: 12px;
        font-weight: 700;
        font-size: 0.85rem;
        white-space: nowrap;
    }
    </style>
""", unsafe_allow_html=True)

st.markdown('<div class="titolo-app">🃏 Burraco Utes Italiano - Classifica e dettaglio degli scores</div>', unsafe_allow_html=True)
st.markdown('<div class="sottotitolo-app">Torneo Mitchell · Università di tutte le età e del tempo libero</div>', unsafe_allow_html=True)

# ── AREA ORGANIZZATORE (MENU LATERALE NASCOSTO DI DEFAULT SU TELEFONO) ─────
with st.sidebar:
    st.header("Area Organizzatore")
    password = st.text_input("Password per aggiornare", type="password")
    
    if password == "utes2026":
        st.success("Accesso effettuato")
        smazzate = st.radio("Tabella VP:", [4, 3], format_func=lambda x: f"{x} smazzate")
        spareggio = st.radio("A pari VP:", ["nessuno", "differenza"], 
                             format_func=lambda x: "Pari merito" if x == "nessuno" else "Diff. punti")
        
        file_caricato = st.file_uploader("Carica il file Excel del torneo", type=["xlsx", "xlsm"])
        
        if file_caricato is not None:
            try:
                xlsx_bytes, cl = cb.elabora_bytes(
                    file_caricato.read(),
                    smazzate=smazzate,
                    spareggio=spareggio
                )
                
                st.session_state["classifica"] = cl
                st.session_state["excel_pronto"] = xlsx_bytes
                
                with open("ultima_classifica.xlsx", "wb") as f:
                    f.write(xlsx_bytes)
                    
                st.success("Classifica aggiornata!")
                
                st.download_button(
                    label="📥 Scarica Excel aggiornato",
                    data=xlsx_bytes,
                    file_name="Burraco_Italiano_Utes_classifica.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            except Exception as e:
                st.error(f"Errore durante l'elaborazione: {e}")

# ── AREA PUBBLICA (SOLA LETTURA OTTIMIZZATA PER SMARTPHONE) ──────────────────
cl_da_mostrare = st.session_state.get("classifica")

if cl_da_mostrare is None:
    try:
        with open("ultima_classifica.xlsx", "rb") as f:
            _, cl_da_mostrare = cb.elabora_bytes(f.read())
    except FileNotFoundError:
        pass

if cl_da_mostrare is not None:
    # Podio compatto in 3 righe sottili
    primi = [r for r in cl_da_mostrare.righe if r.posizione is not None][:3]
    if primi:
        medaglie = {1: "🥇", 2: "🥈", 3: "🥉"}
        html_podio = ""
        for r in primi:
            classe = f"podio-{r.posizione}" if r.posizione in (1, 2, 3) else "podio-3"
            icona = medaglie.get(r.posizione, f"{r.posizione}°")
            html_podio += f"""
            <div class="podio-riga {classe}">
                <span>{icona} {r.nome}</span>
                <span class="podio-vp">{r.totale_vp} VP</span>
            </div>
            """
        st.markdown(html_podio, unsafe_allow_html=True)
        st.write("") # piccolo spazio

    # Costruzione della tabella in sola lettura
    intestazione, righe = cl_da_mostrare.tabella()
    
    # Ordiniamo le colonne mettendo Posizione e Giocatore subito visibili a sinistra su smartphone
    date_str = [d.strftime("%d/%m") for d in cl_da_mostrare.date]
    colonne_mobile = ["Pos.", "Giocatore", "Tot. VP", "Diff.", *date_str]
    
    righe_formattate = []
    for n, riga in enumerate(righe):
        nome, *resto = riga
        ass = cl_da_mostrare.righe[n].assenze
        vp = ["–" if v is None else (f"{v}*" if cl_da_mostrare.date[i] in ass else str(v))
              for i, v in enumerate(resto[:len(cl_da_mostrare.date)])]
        tot, diff, pos = resto[len(cl_da_mostrare.date):]
        
        pos_str = "–" if pos is None else f"{pos}°"
        tot_str = "–" if tot is None else str(tot)
        diff_str = "–" if diff is None else f"{int(round(diff)):+d}".replace("+0", "0")
        
        righe_formattate.append([pos_str, nome, tot_str, diff_str, *vp])

    df = pd.DataFrame(righe_formattate, columns=colonne_mobile)
    
    st.dataframe(
        df,
        use_container_width=True,
        hide_index=True,
        height=450,
        column_config={
            "Pos.": st.column_config.TextColumn(width="small"),
            "Giocatore": st.column_config.TextColumn(width="medium"),
            "Tot. VP": st.column_config.TextColumn(width="small"),
            "Diff.": st.column_config.TextColumn(width="small"),
        }
    )
    
    if any(r.assenze for r in cl_da_mostrare.righe):
        st.caption(f"* Comprende {cl_da_mostrare.vp_assenti} VP assegnati per partite non giocate.")
        
    if cl_da_mostrare.avvisi and password == "utes2026":
        with st.expander(f"⚠️ Avvisi di controllo ({len(cl_da_mostrare.avvisi)})"):
            for avviso in cl_da_mostrare.avvisi:
                st.warning(avviso)
else:
    st.info("In attesa del caricamento della classifica da parte dell'organizzazione UTES.")