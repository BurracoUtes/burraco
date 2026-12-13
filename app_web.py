import streamlit as st
import pandas as pd
import classifica_burraco as cb

st.set_page_config(page_title="Burraco UTES · Classifica", page_icon="🃏", layout="wide")

# Stile grafico con i colori del tavolo da gioco (Verde e Oro)
st.markdown("""
    <style>
    .stApp { background-color: #fbf7ec; }
    h1 { color: #0f4c2a; }
    </style>
""", unsafe_allow_html=True)

st.title("🃏 Burraco UTES · Classifica Torneo Mitchell")
st.caption("Università di tutte le età e del tempo libero")

# ── AREA ORGANIZZATORE (PROTETTA DA PASSWORD) ───────────────────────────────
with st.sidebar:
    st.header("Area Organizzatore")
    password = st.text_input("Password per aggiornare", type="password")
    
    # Cambia "utes2026" con la password che preferisci
    if password == "utes2026":
        st.success("Accesso effettuato")
        smazzate = st.radio("Tabella VP:", [4, 3], format_func=lambda x: f"{x} smazzate")
        spareggio = st.radio("A pari VP:", ["nessuno", "differenza"], 
                             format_func=lambda x: "Pari merito" if x == "nessuno" else "Diff. punti")
        
        file_caricato = st.file_uploader("Carica il file Excel del torneo", type=["xlsx", "xlsm"])
        
        if file_caricato is not None:
            try:
                # Usa direttamente la funzione web già pronta nel tuo file!
                xlsx_bytes, cl = cb.elabora_bytes(
                    file_caricato.read(),
                    smazzate=smazzate,
                    spareggio=spareggio
                )
                
                # Salva in memoria per la visualizzazione pubblica
                st.session_state["classifica"] = cl
                st.session_state["excel_pronto"] = xlsx_bytes
                
                # Salva anche su disco per mantenerla visibile agli altri utenti
                with open("ultima_classifica.xlsx", "wb") as f:
                    f.write(xlsx_bytes)
                    
                st.success("Classifica calcolata e pubblicata!")
                
                st.download_button(
                    label="📥 Scarica Excel aggiornato",
                    data=xlsx_bytes,
                    file_name="Burraco_Italiano_Utes_classifica.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            except Exception as e:
                st.error(f"Errore durante l'elaborazione: {e}")

# ── AREA PUBBLICA (SOLA LETTURA PER I GIOCATORI) ─────────────────────────────
cl_da_mostrare = st.session_state.get("classifica")

# Se l'utente apre la pagina senza aver caricato nulla, legge l'ultimo file salvato
if cl_da_mostrare is None:
    try:
        with open("ultima_classifica.xlsx", "rb") as f:
            _, cl_da_mostrare = cb.elabora_bytes(f.read())
    except FileNotFoundError:
        pass

if cl_da_mostrare is not None:
    # Podio dei primi 3
    primi = [r for r in cl_da_mostrare.righe if r.posizione is not None][:3]
    if primi:
        st.subheader("🏆 Podio attuale")
        cols = st.columns(len(primi))
        medaglie = {1: "🥇 1° Posto", 2: "🥈 2° Posto", 3: "🥉 3° Posto"}
        for col, r in zip(cols, primi):
            titolo = medaglie.get(r.posizione, f"{r.posizione}° Posto")
            col.metric(label=titolo, value=r.nome, delta=f"{r.totale_vp} VP")

    st.divider()
    
    # Costruzione della tabella in sola lettura
    intestazione, righe = cl_da_mostrare.tabella()
    
    # Formatta le date e gli asterischi delle assenze come faceva il tuo programma
    intestazione_formattata = [
        d.strftime("%d/%m/%y") if hasattr(d, "strftime") else str(d) 
        for d in intestazione
    ]
    
    righe_formattate = []
    for n, riga in enumerate(righe):
        nome, *resto = riga
        ass = cl_da_mostrare.righe[n].assenze
        vp = ["–" if v is None else (f"{v}*" if cl_da_mostrare.date[i] in ass else str(v))
              for i, v in enumerate(resto[:len(cl_da_mostrare.date)])]
        tot, diff, pos = resto[len(cl_da_mostrare.date):]
        
        pos_str = "–" if pos is None else f"{pos}°"
        tot_str = "–" if tot is None else str(tot)
        diff_str = "–" if diff is None else f"{int(round(diff)):+d}".replace("+", "+")
        
        righe_formattate.append([nome, *vp, tot_str, diff_str, pos_str])

    df = pd.DataFrame(righe_formattate, columns=intestazione_formattata)
    
    st.subheader("📊 Classifica Generale")
    st.dataframe(df, use_container_width=True, hide_index=True)
    
    if any(r.assenze for r in cl_da_mostrare.righe):
        st.caption(f"* Comprende {cl_da_mostrare.vp_assenti} VP assegnati per partite non giocate.")
        
    if cl_da_mostrare.avvisi and password == "utes2026":
        with st.expander(f"⚠️ Avvisi di controllo ({len(cl_da_mostrare.avvisi)})"):
            for avviso in cl_da_mostrare.avvisi:
                st.warning(avviso)
else:
    st.info("In attesa del caricamento della classifica da parte dell'organizzazione UTES.")