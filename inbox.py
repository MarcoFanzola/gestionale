"""
inbox.py - Funzione "core": rileva i file caricati dallo smartphone nella
cartella inbox_da_mobile/ (sincronizzata con OneDrive) e permette di smistarli
in archivio_documenti/<categoria>/<anno>/, registrandoli nella tabella
`documenti`.

Ogni modulo può proporre le proprie categorie di archiviazione dichiarandole in
MODULE_INFO["categorie_documenti"] = ["Polizze", "Carte", ...].
"""
from __future__ import annotations

import os
import re
import shutil
import unicodedata
from datetime import date, datetime
from pathlib import Path

import streamlit as st

import database as db

IMMAGINI = {".jpg", ".jpeg", ".png", ".webp", ".gif", ".bmp"}
IGNORATI = {"desktop.ini", "thumbs.db", ".ds_store"}
CATEGORIA_GENERALE = "Generale"
CESTINO = "_cestino"


# --------------------------------------------------------------------------
# Utilità file
# --------------------------------------------------------------------------
def _ignorato(p: Path) -> bool:
    nome = p.name.lower()
    return (
        nome in IGNORATI
        or nome.startswith((".", "~$"))
        or nome.endswith((".tmp", ".partial", ".crdownload"))
    )


def elenca_file() -> list[Path]:
    if not db.INBOX_DIR.exists():
        return []
    files = [p for p in db.INBOX_DIR.rglob("*") if p.is_file() and not _ignorato(p)]
    return sorted(files, key=lambda p: p.stat().st_mtime, reverse=True)


def conta_file() -> int:
    try:
        return len(elenca_file())
    except OSError:
        return 0


def slug(testo: str) -> str:
    testo = unicodedata.normalize("NFKD", testo).encode("ascii", "ignore").decode()
    testo = re.sub(r"[^\w\s-]", "", testo).strip()
    return re.sub(r"[\s]+", "_", testo) or "file"


def _nome_libero(cartella: Path, nome: str) -> Path:
    dest = cartella / nome
    stem, suffix = dest.stem, dest.suffix
    i = 1
    while dest.exists():
        dest = cartella / f"{stem}_{i}{suffix}"
        i += 1
    return dest


def _dimensione(byte: int) -> str:
    for unita in ("B", "KB", "MB", "GB"):
        if byte < 1024:
            return f"{byte:.0f} {unita}"
        byte /= 1024
    return f"{byte:.1f} TB"


def categorie(moduli) -> dict[str, str | None]:
    """{categoria: modulo_id} raccolte dai moduli + 'Generale'."""
    out: dict[str, str | None] = {}
    for meta, _ in moduli:
        for cat in meta.get("categorie_documenti", []) or []:
            out.setdefault(cat, meta["id"])
    out[CATEGORIA_GENERALE] = None
    return out


def archivia(sorgente: Path, categoria: str, modulo_id: str | None,
             nuovo_nome: str, descrizione: str = "", data_documento: date | None = None) -> str:
    anno = (data_documento or date.today()).year
    cartella = db.ARCHIVIO_DIR / slug(categoria) / str(anno)
    cartella.mkdir(parents=True, exist_ok=True)
    nome = slug(Path(nuovo_nome).stem) + sorgente.suffix.lower()
    dest = _nome_libero(cartella, nome)
    shutil.move(str(sorgente), str(dest))
    rel = db.percorso_relativo(dest)
    db.esegui(
        """INSERT INTO documenti (nome_file, percorso_relativo, categoria, modulo_id,
               descrizione, nome_originale, data_documento)
           VALUES (?,?,?,?,?,?,?)""",
        (dest.name, rel, categoria, modulo_id, descrizione, sorgente.name,
         data_documento.isoformat() if data_documento else None),
    )
    return rel


def sposta_nel_cestino(sorgente: Path) -> None:
    cartella = db.ARCHIVIO_DIR / CESTINO
    cartella.mkdir(parents=True, exist_ok=True)
    shutil.move(str(sorgente), str(_nome_libero(cartella, sorgente.name)))


def apri_con_programma_predefinito(p: Path) -> bool:
    if hasattr(os, "startfile"):  # Windows
        os.startfile(str(p))  # noqa: S606 - app locale, file dell'utente
        return True
    return False


def anteprima(p: Path, altezza: int = 520) -> None:
    ext = p.suffix.lower()
    try:
        if ext in IMMAGINI:
            st.image(str(p))
        elif ext == ".pdf" and hasattr(st, "pdf"):
            try:
                st.pdf(str(p), height=altezza)
            except Exception:
                st.info("Anteprima PDF non disponibile qui: usa 'Apri file'.")
        elif ext == ".heic":
            st.info("Le foto HEIC non hanno anteprima nel browser: usa 'Apri file'. "
                    "Suggerimento: imposta la fotocamera Android su JPG.")
        else:
            st.info("Nessuna anteprima per questo tipo di file: usa 'Apri file'.")
    except OSError as e:
        st.warning(f"File non leggibile (OneDrive lo sta ancora scaricando?): {e}")


# --------------------------------------------------------------------------
# Interfaccia
# --------------------------------------------------------------------------
def render(moduli) -> None:
    st.title("📥 Inbox da mobile")
    st.caption("Carica foto o PDF dal telefono nella cartella OneDrive "
               "`inbox_da_mobile`: appaiono qui, pronti da smistare.")

    if msg := st.session_state.pop("_inbox_msg", None):
        st.success(msg)

    tab_inbox, tab_archivio = st.tabs(["Da smistare", "Archivio documenti"])
    cat_map = categorie(moduli)
    elenco_cat = list(cat_map)

    with tab_inbox:
        if st.button("🔄 Aggiorna elenco"):
            st.rerun()
        files = elenca_file()
        if not files:
            st.success("Inbox vuota: nessun file da smistare. 🎉")
        else:
            _render_smistamento(files, cat_map, elenco_cat)

    with tab_archivio:
        _render_archivio(elenco_cat)


def _render_smistamento(files, cat_map, elenco_cat) -> None:
    etichette = {
        str(p): f"{p.relative_to(db.INBOX_DIR).as_posix()}  ·  "
                f"{_dimensione(p.stat().st_size)}  ·  "
                f"{datetime.fromtimestamp(p.stat().st_mtime):%d/%m/%Y %H:%M}"
        for p in files
    }
    scelto = st.selectbox(f"File in arrivo ({len(files)})", list(etichette),
                          format_func=etichette.get, key="inbox_file")
    p = Path(scelto)

    col_prev, col_form = st.columns([3, 2], gap="large")
    with col_prev:
        anteprima(p)
    with col_form:
        st.subheader("Smista il file")
        if st.button("🗎 Apri file", help="Apre il file con il programma predefinito di Windows"):
            if not apri_con_programma_predefinito(p):
                st.warning("Funzione disponibile solo su Windows.")
        with st.form(f"smista_{p.name}"):
            categoria = st.selectbox("Categoria di destinazione", elenco_cat)
            nuovo_nome = st.text_input("Nome del file in archivio", value=p.stem)
            data_doc = st.date_input("Data del documento", value=date.today(), format="DD/MM/YYYY")
            descrizione = st.text_area("Descrizione / note", height=80)
            if st.form_submit_button("📁 Archivia", type="primary"):
                try:
                    rel = archivia(p, categoria, cat_map[categoria], nuovo_nome, descrizione, data_doc)
                    st.session_state["_inbox_msg"] = f"Archiviato in `{rel}`"
                    st.rerun()
                except PermissionError:
                    st.error("Il file è bloccato (OneDrive lo sta sincronizzando?). Riprova tra poco.")
        with st.popover("🗑️ Scarta"):
            st.write("Il file verrà spostato in `archivio_documenti/_cestino/`.")
            if st.button("Conferma scarto", key=f"scarta_{p.name}"):
                sposta_nel_cestino(p)
                st.session_state["_inbox_msg"] = f"'{p.name}' spostato nel cestino."
                st.rerun()

    if len(files) > 1:
        with st.expander("⚡ Smistamento multiplo"):
            with st.form("smista_multi"):
                scelti = st.multiselect("File", list(etichette), format_func=etichette.get)
                categoria = st.selectbox("Categoria", elenco_cat, key="multi_cat")
                descrizione = st.text_input("Descrizione comune (facoltativa)")
                if st.form_submit_button("Archivia selezionati") and scelti:
                    for s in scelti:
                        sp = Path(s)
                        archivia(sp, categoria, cat_map[categoria], sp.stem, descrizione)
                    st.session_state["_inbox_msg"] = f"{len(scelti)} file archiviati in '{categoria}'."
                    st.rerun()


def _render_archivio(elenco_cat) -> None:
    c1, c2 = st.columns([1, 2])
    filtro_cat = c1.multiselect("Categoria", elenco_cat, key="arch_cat")
    testo = c2.text_input("Cerca (nome o descrizione)", key="arch_txt")
    df = db.leggi_df("SELECT * FROM documenti ORDER BY archiviato_il DESC")
    if df.empty:
        st.info("Nessun documento archiviato.")
        return
    if filtro_cat:
        df = df[df["categoria"].isin(filtro_cat)]
    if testo:
        t = testo.lower()
        df = df[df["nome_file"].str.lower().str.contains(t, regex=False)
                | df["descrizione"].fillna("").str.lower().str.contains(t, regex=False)]
    ev = st.dataframe(
        df[["nome_file", "categoria", "data_documento", "descrizione", "archiviato_il", "percorso_relativo"]],
        hide_index=True, on_select="rerun", selection_mode="single-row", key="arch_tab",
        column_config={"nome_file": "File", "categoria": "Categoria", "data_documento": "Data doc.",
                       "descrizione": "Descrizione", "archiviato_il": "Archiviato il",
                       "percorso_relativo": "Percorso"},
    )
    righe = ev.selection.rows if ev else []
    if righe:
        riga = df.iloc[righe[0]]
        p = db.percorso_assoluto(riga["percorso_relativo"])
        c1, c2 = st.columns(2)
        if c1.button("🗎 Apri file selezionato"):
            if not p.exists():
                st.error("File non trovato su disco.")
            elif not apri_con_programma_predefinito(p):
                st.warning("Funzione disponibile solo su Windows.")
        if p.exists():
            c2.download_button("⬇️ Scarica", p.read_bytes(), file_name=p.name)
