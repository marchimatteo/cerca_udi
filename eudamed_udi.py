#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Cerca nel dataset EUDAMED UDI (download bulk) ogni REF presente in un file .xlsx
e produce un file Excel di risultato nella cartella del programma.

All'avvio scarica il dataset completo (CSV compresso, ~1,3 GB) nella sottocartella
"dati_eudamed", a meno che non ne sia gia' stato scaricato uno completo da meno di
7 giorni: in quel caso lo riutilizza.

Dipendenze:  pip install requests openpyxl
"""

import csv
import gzip
import io
import json
import sys
import time
from datetime import datetime, timedelta
from pathlib import Path

import requests
from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import PatternFill, Font

# --- Dataset bulk EUDAMED -------------------------------------------------------
DATASET_URL = "https://api.datalake.sante.service.ec.europa.eu/eudamed-udi-full"
DATASET_PARAMS = {"format": "csv", "api-version": "v1.0"}
CARTELLA_DATI = "dati_eudamed"
NOME_DATASET = "eudamed-udi-full.csv.gz"
NOME_META = "eudamed-udi-full.meta.json"
VALIDITA_GIORNI = 7          # oltre questa eta' il dataset viene riscaricato
MAX_TENTATIVI = 20           # tentativi di download/ripresa
ATTESA_RETRY = 30            # secondi tra un tentativo e il successivo
TIMEOUT = (30, 300)          # (connessione, lettura) in secondi
CHUNK = 8 * 1024 * 1024      # 8 MB

# Campi del dataset usati dal programma (nomi colonna del CSV)
COL_REF = "REFERENCE"
COL_CAMPI = ["MF_NAME", "TRADE_NAME", "DEVICE_NAME", "PRIMARY_DI", "BASIC_UDI"]

REF_VUOTO = "#REF VUOTO"
NON_TROVATO = "#NON TROVATO"

INTESTAZIONI = [
    "PRODUTTORE", "EU_PRODUTTORE", "REF", "DESCRIZIONE",
    "EU_TRADE_NAME", "EU_DEVICE_NAME", "EU_UDI", "EU_BASIC_UDI", "N_RISULTATI", "STESSO_PRODUTTORE"
]


def cartella_programma() -> Path:
    if getattr(sys, "frozen", False):  # eseguibile creato con PyInstaller
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


# ------------------------------------------------------------------------------
# Download del dataset
# ------------------------------------------------------------------------------
def gzip_valido(percorso: Path) -> bool:
    """Verifica che l'archivio GZIP sia integro leggendolo per intero."""
    try:
        vuoto = True
        with gzip.open(percorso, "rb") as f:
            while True:
                blocco = f.read(CHUNK)
                if not blocco:
                    break
                vuoto = False
        return not vuoto
    except (OSError, EOFError):
        return False


def scarica_dataset(destinazione: Path, meta: Path) -> None:
    """
    Scarica il dataset in un file temporaneo (.part), con ripresa automatica in caso di
    interruzione. Il file definitivo viene sostituito solo a download completato e validato.
    """
    part = destinazione.with_name(destinazione.name + ".part")
    part.unlink(missing_ok=True)  # ogni esecuzione parte da un file vuoto

    etag = None
    totale = None
    completo = False

    for tentativo in range(1, MAX_TENTATIVI + 1):
        presenti = part.stat().st_size if part.exists() else 0
        headers = {}
        if presenti and etag:
            # riprende dall'ultimo byte, assicurandosi che sia ancora lo stesso file
            headers = {"Range": f"bytes={presenti}-", "If-Match": etag}

        try:
            with requests.get(DATASET_URL, params=DATASET_PARAMS, headers=headers,
                              stream=True, timeout=TIMEOUT) as r:
                if r.status_code == 412:  # nel frattempo e' stato pubblicato un nuovo file
                    print("\n  Nuovo file pubblicato durante il download: riparto da zero.")
                    part.unlink(missing_ok=True)
                    etag = None
                    continue
                if r.status_code == 416:  # range non valido: o e' gia' completo o riparto
                    if totale and presenti == totale:
                        completo = True
                        break
                    part.unlink(missing_ok=True)
                    etag = None
                    continue
                r.raise_for_status()

                if r.status_code == 200:  # file intero
                    etag = r.headers.get("ETag")
                    totale = int(r.headers["Content-Length"])
                    modo = "wb"
                else:                     # 206: ripresa
                    modo = "ab"

                with open(part, modo) as f:
                    for blocco in r.iter_content(chunk_size=CHUNK):
                        f.write(blocco)
                        if totale:
                            scaricati = f.tell()
                            print(f"\r  Scaricati {scaricati / 1e6:,.0f} / {totale / 1e6:,.0f} MB "
                                  f"({scaricati / totale:.0%})", end="", flush=True)
            print()

            if totale is not None and part.stat().st_size == totale:
                completo = True
                break
            print(f"  Download incompleto (tentativo {tentativo}), riprendo...")
        except requests.RequestException as e:
            print(f"\n  Tentativo {tentativo} interrotto: {e}")

        time.sleep(ATTESA_RETRY)

    if not completo:
        raise RuntimeError("Download non completato")

    print("  Verifica integrita' del file scaricato...")
    if not gzip_valido(part):
        part.unlink(missing_ok=True)
        raise RuntimeError("Il file scaricato non e' un GZIP valido")

    # sostituzione del vecchio dataset solo ora che il nuovo e' completo e validato
    part.replace(destinazione)
    meta.write_text(
        json.dumps({"scaricato_il": datetime.now().isoformat(), "etag": etag}),
        encoding="utf-8",
    )


def data_download(meta: Path):
    """Data dell'ultimo download completato con successo (None se non nota)."""
    try:
        dati = json.loads(meta.read_text(encoding="utf-8"))
        return datetime.fromisoformat(dati["scaricato_il"])
    except Exception:
        return None


def prepara_dataset(cartella: Path) -> Path:
    """Restituisce il percorso del dataset da usare, scaricandolo se necessario."""
    cartella_dati = cartella / CARTELLA_DATI
    cartella_dati.mkdir(exist_ok=True)
    dataset = cartella_dati / NOME_DATASET
    meta = cartella_dati / NOME_META

    data = data_download(meta) if dataset.exists() else None
    if data and datetime.now() - data < timedelta(days=VALIDITA_GIORNI):
        print(f"Uso il dataset EUDAMED gia' scaricato il {data:%d/%m/%Y %H:%M} "
              f"(meno di {VALIDITA_GIORNI} giorni).\n")
        return dataset

    print("Scarico il dataset EUDAMED completo (circa 1,3 GB, puo' richiedere diversi minuti)...")
    try:
        scarica_dataset(dataset, meta)
        print("Download completato e verificato.\n")
        return dataset
    except Exception as e:
        print(f"\nDownload non riuscito: {e}")
        if data:
            risposta = input(f"Esiste un dataset precedente del {data:%d/%m/%Y}. "
                             "Vuoi usare quello? (s/n): ").strip().lower()
            if risposta in ("s", "si", "y", "yes"):
                return dataset
        sys.exit(1)


# ------------------------------------------------------------------------------
# Lettura file utente
# ------------------------------------------------------------------------------
def scegli_file() -> Path:
    """Chiede all'utente di caricare il file .xlsx (finestra di dialogo o, in alternativa, da terminale)."""
    print("Seleziona il file .xlsx da elaborare "
          "(colonne: A=PRODUTTORE, B=REF, C=DESCRIZIONE, intestazione in prima riga)...")
    percorso = ""
    try:
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        percorso = filedialog.askopenfilename(
            title="Carica il file Excel (.xlsx)",
            filetypes=[("File Excel", "*.xlsx")],
        )
        root.destroy()
    except Exception:
        percorso = input("Percorso del file .xlsx: ").strip().strip('"')

    if not percorso:
        print("Nessun file selezionato. Uscita.")
        sys.exit(1)
    return Path(percorso)


def come_testo(valore) -> str:
    """Converte il valore di una cella in testo (3451.0 -> '3451')."""
    if valore is None:
        return ""
    if isinstance(valore, float) and valore.is_integer():
        return str(int(valore))
    return str(valore).strip()


def leggi_righe(percorso: Path):
    wb = load_workbook(percorso, read_only=True, data_only=True)
    ws = wb.active
    righe = []
    for produttore, ref, descrizione, *_ in ws.iter_rows(
        min_row=2, max_col=3, values_only=True
    ):
        # salta le righe completamente vuote
        if produttore is None and ref is None and descrizione is None:
            continue
        righe.append((come_testo(produttore), come_testo(ref), come_testo(descrizione)))
    wb.close()
    return righe


def normalizza_stringa(s: str | None) -> str:
    if s is None:
        return ""
    return s.casefold().strip().replace(".", "").replace(",", "")


def chiave_ref(ref: str | None) -> str:
    """Chiave di confronto per i REF: senza distinzione maiuscole/minuscole e senza spazi ai bordi."""
    return (ref or "").casefold().strip()


# ------------------------------------------------------------------------------
# Ricerca nel dataset
# ------------------------------------------------------------------------------
def costruisci_indice(dataset: Path, refs_cercati: set[str]) -> dict[str, list[dict]]:
    """
    Legge il dataset (CSV GZIP) una sola volta, in streaming e senza decomprimerlo su disco,
    e tiene in memoria solo le righe il cui REFERENCE e' tra quelli cercati.
    """
    csv.field_size_limit(2**31 - 1)
    indice: dict[str, list[dict]] = {}

    with gzip.open(dataset, "rb") as grezzo, \
            io.TextIOWrapper(grezzo, encoding="utf-8", newline="") as testo:
        lettore = csv.reader(testo)
        intestazione = next(lettore, None)
        if not intestazione:
            raise RuntimeError("Il dataset e' vuoto")

        posizioni = {nome: i for i, nome in enumerate(intestazione)}
        mancanti = [c for c in [COL_REF, *COL_CAMPI] if c not in posizioni]
        if mancanti:
            raise RuntimeError(f"Colonne non trovate nel dataset: {', '.join(mancanti)}")

        i_ref = posizioni[COL_REF]
        i_campi = {c: posizioni[c] for c in COL_CAMPI}
        ultima_colonna = max([i_ref, *i_campi.values()])

        letti = 0
        for riga in lettore:
            letti += 1
            if letti % 500_000 == 0:
                print(f"  Righe lette: {letti:,}".replace(",", "."), end="\r", flush=True)
            if len(riga) <= ultima_colonna:
                continue  # riga malformata o incompleta
            chiave = chiave_ref(riga[i_ref])
            if chiave in refs_cercati:
                indice.setdefault(chiave, []).append(
                    {campo: riga[i] for campo, i in i_campi.items()}
                )

    print(f"  Righe lette: {letti:,}".replace(",", ".") + "          ")
    return indice


def salva_risultato(righe_out, cartella: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Risultato"
    ws.append(INTESTAZIONI)
    for r in righe_out:
        ws.append(r)

    larghezze = [28, 28, 20, 40, 20, 20, 22, 22, 14, 14]
    for i, l in enumerate(larghezze):
        ws.column_dimensions[chr(ord("A") + i)].width = l
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    # REF, UDI e BASIC UDI sempre come testo (evita perdita di zeri iniziali)
    for riga in ws.iter_rows(min_row=2):
        for idx in (2, 6, 7):
            riga[idx].number_format = "@"

    # Formattazione condizionale (colori predefiniti di Excel), righe A:J
    ultima_riga = max(ws.max_row, 2)
    intervallo = f"A2:J{ultima_riga}"

    # giallo_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
    # giallo_font = Font(color="9C5700")
    verde_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    verde_font = Font(color="006100")
    rosso_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    rosso_font = Font(color="9C0006")

    # 1) Verde: colonna I = "SI"
    ws.conditional_formatting.add(
        intervallo,
        FormulaRule(
            formula=['AND(UPPER(TRIM($J2))="SI",$I2=1)'],
            fill=verde_fill,
            font=verde_font,
            stopIfTrue=True,
        ),
    )
    # 2) Rosso: colonna H = 0 o vuota
    ws.conditional_formatting.add(
        intervallo,
        FormulaRule(
            formula=['OR($H2="",$I2=0)'],
            fill=rosso_fill,
            font=rosso_font,
            stopIfTrue=True,
        ),
    )

    nome = f"risultato_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    destinazione = cartella / nome
    wb.save(destinazione)
    return destinazione


def main():
    cartella = cartella_programma()

    # 1) dataset EUDAMED: riuso se recente, altrimenti download
    dataset = prepara_dataset(cartella)

    # 2) file Excel dell'utente
    file_input = scegli_file()
    try:
        righe = leggi_righe(file_input)
    except Exception as e:
        print(f"Impossibile leggere il file: {e}")
        sys.exit(1)

    totale = len(righe)
    if totale == 0:
        print("Il file non contiene righe da elaborare.")
        sys.exit(0)

    # 3) lettura del dataset, tenendo solo i REF richiesti
    print(f"Righe da elaborare: {totale}\n")
    refs_cercati = {chiave_ref(ref) for _, ref, _ in righe if ref}
    print(f"Ricerca di {len(refs_cercati)} REF distinti nel dataset...")
    try:
        indice = costruisci_indice(dataset, refs_cercati)
    except Exception as e:
        print(f"Impossibile leggere il dataset: {e}")
        sys.exit(1)
    print()

    # 4) confronto riga per riga (logica invariata rispetto alla versione con API)
    risultati = []

    try:
        for n, (produttore, ref, descrizione) in enumerate(righe, start=1):
            print(f"Riga {n} di {totale}  (REF: {ref or '-'})", end=" ... ", flush=True)
            produttore_corrisponde = "NO"

            if not ref:
                risultati.append([
                    produttore,
                    REF_VUOTO,
                    ref,
                    descrizione,
                    REF_VUOTO,
                    REF_VUOTO,
                    REF_VUOTO,
                    REF_VUOTO,
                    0,
                    produttore_corrisponde
                ])
                print("REF vuoto")
                continue

            trovati = indice.get(chiave_ref(ref), [])

            if not trovati:
                risultati.append([
                    produttore,
                    NON_TROVATO,
                    ref,
                    descrizione,
                    NON_TROVATO,
                    NON_TROVATO,
                    NON_TROVATO,
                    NON_TROVATO,
                    0,
                    produttore_corrisponde
                ])
                print("non trovato")
                continue

            da_includere = []
            # Se il produttore corrisponde, salvo solo quel risultato ed ignoro altri falsi positivi
            produttore_normalizzato = normalizza_stringa(produttore)
            if produttore_normalizzato:
                for item in trovati:
                    if produttore_normalizzato == normalizza_stringa(item.get("MF_NAME")):
                        da_includere.append(item)
                        produttore_corrisponde = "SI"

            if len(da_includere) == 0:
                da_includere = trovati

            for item in da_includere:
                risultati.append([
                    produttore,
                    item.get("MF_NAME") or "",
                    ref,
                    descrizione,
                    item.get("TRADE_NAME") or "",
                    item.get("DEVICE_NAME") or "",
                    item.get("PRIMARY_DI") or "",
                    item.get("BASIC_UDI") or "",
                    len(da_includere),
                    produttore_corrisponde
                ])
            print(f"{len(da_includere)} risultat{'o' if len(da_includere) == 1 else 'i'}")

    except KeyboardInterrupt:
        print("\nInterrotto dall'utente: salvo i risultati parziali.")

    destinazione = salva_risultato(risultati, cartella)
    print(f"\nCompletato. File di risultato salvato in:\n{destinazione}")


if __name__ == "__main__":
    main()
