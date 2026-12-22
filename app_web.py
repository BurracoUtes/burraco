import io
import openpyxl
import streamlit as st
import pandas as pd
import classifica_burraco as cb

st.set_page_config(
    page_title="Burraco Utes Italiano - Classifica e dettaglio degli scores",
    page_icon="🃏",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# Stile CSS ottimizzato per smartphone
st.markdown("""
    <style>
    .stApp { background-color: #fbf7ec; }
    .block-container { padding-top: 2.8rem !important; padding-bottom: 2rem; }
    .titolo-app {
        color: #0f4c2a;
        font-size: 1.3rem;
        font-weight: 800;
        line-height: 1.25;
        margin-bottom: 0.25rem;
    }
    .sottotitolo-app {
        color: #6b7280;
        font-size: 0.85rem;
        margin-bottom: 0.9rem;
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


def elabora_solo_partite(raw_bytes: bytes, smazzate: int = 4, spareggio: str = "nessuno"):
    """Legge 'partite effettuate' e 'score iniziale', ignorando il vecchio foglio 'classifica'."""
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes))
    partite, _, avvisi = cb.leggi_partite(wb)
    score, avvisi_score = cb.leggi_score_iniziale(wb)
    
    # elenco_nomi=[]: i giocatori arrivano dalle partite e dallo score iniziale
    cl = cb.calcola_classifica(
        partite=partite,
        elenco_nomi=[],
        smazzate=smazzate,
        spareggio=spareggio,
        score_iniziale=score
    )
    cl.avvisi = avvisi + avvisi_score + cl.avvisi
    
    # Riscrive il foglio 'classifica' pulito per il download Excel
    cb.scrivi_classifica(wb, cl)
    uscita = io.BytesIO()
    wb.save(uscita)
    return uscita.getvalue(), cl


# ── AREA ORGANIZZATORE ───────────────────────────────────────────────────────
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
                raw_bytes = file_caricato.read()
                xlsx_bytes, cl = elabora_solo_partite(
                    raw_bytes,
                    smazzate=smazzate,
                    spareggio=spareggio
                )
                
                st.session_state["classifica"] = cl
                st.session_state["excel_pronto"] = xlsx_bytes
                
                with open("ultima_classifica.xlsx", "wb") as f:
                    f.write(xlsx_bytes)
                    
                st.success("Classifica e partite aggiornate!")
                
                st.download_button(
                    label="📥 Scarica Excel aggiornato",
                    data=xlsx_bytes,
                    file_name="Burraco_Italiano_Utes_classifica.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            except Exception as e:
                st.error(f"Errore durante l'elaborazione: {e}")

# ── RECUPERO DATI SALVATI ────────────────────────────────────────────────────
cl_da_mostrare = st.session_state.get("classifica")
bytes_excel = st.session_state.get("excel_pronto")

if cl_da_mostrare is None or bytes_excel is None:
    try:
        with open("ultima_classifica.xlsx", "rb") as f:
            bytes_excel = f.read()
            _, cl_da_mostrare = elabora_solo_partite(bytes_excel)
    except FileNotFoundError:
        pass

# ── AREA PUBBLICA A SCHEDE (CLASSIFICA + DETTAGLIO PARTITE) ──────────────────
if cl_da_mostrare is not None:
    tab1, tab2 = st.tabs(["🏆 Classifica Generale", "📋 Dettaglio Partite"])

    # SCHEDA 1: CLASSIFICA E PODIO
    with tab1:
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
            st.write("")

        intestazione, righe = cl_da_mostrare.tabella()
        date_str = [d.strftime("%d/%m/%y") for d in cl_da_mostrare.date]
        colonne_score = ["Iniziale"] if cl_da_mostrare.con_score else []
        colonne_mobile = ["Pos.", "Giocatore", "Tot. VP", "Diff.", *colonne_score, *date_str]
        
        righe_formattate = []
        for n, riga in enumerate(righe):
            nome, *resto = riga
            iniziale = [str(resto.pop(0))] if cl_da_mostrare.con_score else []
            ass = cl_da_mostrare.righe[n].assenze
            vp = ["–" if v is None else (f"{v}*" if cl_da_mostrare.date[i] in ass else str(v))
                  for i, v in enumerate(resto[:len(cl_da_mostrare.date)])]
            tot, diff, pos = resto[len(cl_da_mostrare.date):]
            
            pos_str = "–" if pos is None else f"{pos}°"
            tot_str = "–" if tot is None else str(tot)
            diff_str = "–" if diff is None else f"{int(round(diff)):+d}".replace("+0", "0")
            
            righe_formattate.append([pos_str, nome, tot_str, diff_str, *iniziale, *vp])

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

    # SCHEDA 2: DETTAGLIO PARTITE
    with tab2:
        if bytes_excel is not None:
            try:
                wb = openpyxl.load_workbook(io.BytesIO(bytes_excel), data_only=True)
                partite, _, _ = cb.leggi_partite(wb)
                
                partite_ordinate = sorted(partite, key=lambda p: p.data, reverse=True)
                
                righe_dettaglio = []
                for p in partite_ordinate:
                    righe_dettaglio.append({
                        "Data": p.data.strftime("%d/%m/%y"),
                        "Coppia Fissa": f"{p.fissa[0]} - {p.fissa[1]}",
                        "Coppia Mobile": f"{p.mobile[0]} - {p.mobile[1]}",
                        "Punti Fissa": int(round(p.punti_fissa)),
                        "Punti Mobile": int(round(p.punti_mobile)),
                    })
                
                df_partite = pd.DataFrame(righe_dettaglio)

                cerca = st.text_input("🔍 Cerca giocatore o data (es. Rossi oppure 13/12/26):", "")
                if cerca.strip() and not df_partite.empty:
                    maschera = df_partite.astype(str).apply(
                        lambda col: col.str.contains(cerca.strip(), case=False, na=False)
                    ).any(axis=1)
                    df_partite = df_partite[maschera]

                st.dataframe(df_partite, use_container_width=True, hide_index=True, height=480)
                st.caption(f"Totale partite visualizzate: {len(df_partite)}")
            except Exception as e:
                st.warning(f"Impossibile leggere le partite: {e}")

    if cl_da_mostrare.avvisi and password == "utes2026":
        with st.expander(f"⚠️ Avvisi di controllo ({len(cl_da_mostrare.avvisi)})"):
            for avviso in cl_da_mostrare.avvisi:
                st.warning(avviso)
else:
    st.info("In attesa del caricamento della classifica da parte dell'organizzazione UTES.")