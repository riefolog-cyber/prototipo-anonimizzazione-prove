#!/usr/bin/env python3
"""Unisce la risposta dell'agente IA con la mappa locale e prepara la tabella per il docente.

Legge la risposta dell'agente (tabella CSV chiesta in DA_CONDIVIDERE_con_agente.md),
la incrocia con NON_CONDIVIDERE_mappa_identita.csv e produce
NON_CONDIVIDERE_valutazioni_da_confermare.csv con: codice, studente, segnalazioni
dell'agente, feedback proposto, incertezza, l'eventuale proposta di voto dell'agente
(voto_proposto_ia + motivazione_voto, NON vincolante) e tre colonne vuote da compilare
a mano (voto_docente, decisione_docente, note_docente). Nessun voto viene calcolato dal
programma: decide il docente. Il file di uscita contiene i nomi: resta solo in locale.

La risposta dell'agente e' testo esterno: viene ripulita dai caratteri di controllo
e le celle vengono neutralizzate per Excel (comuni.testo_sicuro_csv) prima di
scrivere il CSV, cosi' nessun contenuto puo' diventare una formula.

Uso:
  python trascodifica.py risposta_agente.txt --lotto uscita-classe
"""

import argparse
import contextlib
import csv
import io
import re
import shutil
import sys
from datetime import datetime
from html import escape
from pathlib import Path
from urllib.parse import quote

from comuni import (
    CARTELLA_BACKUP,
    CARTELLA_FEEDBACK,
    FILE_BUNDLE,
    FILE_MAPPA,
    FILE_REGISTRO,
    FILE_REGISTRO_ANONIMO,
    FILE_REGISTRO_ANONIMO_HTML,
    FILE_REGISTRO_ANONIMO_XLSX,
    FILE_REGISTRO_HTML,
    FILE_REGISTRO_XLSX,
    FILE_VALUTAZIONI,
    FILE_VALUTAZIONI_XLSX,
    MAX_BACKUP,
    MAX_FILE_CSV,
    NOMI_RISERVATI_WINDOWS,
    VERSIONE,
    bundle_chiede_voto,
    codice_valido,
    leggi_bytes_limitato,
    leggi_righe_csv,
    pota_backup,
    scrivi_bytes_sicuro,
    scrivi_righe_csv,
    scrivi_testo_sicuro,
)
from excel import leggi_xlsx, scrivi_xlsx

COLONNE_DOCENTE = ["voto_docente", "decisione_docente", "note_docente"]
# Colonne che il docente puo' compilare in Excel e riportare nella tabella CSV.
COLONNE_IMPORTABILI = (*COLONNE_DOCENTE, "feedback_finale")
# I due file vengono scritti insieme dal programma: oltre questa tolleranza l'Excel
# e' stato salvato dopo (quindi puo' contenere voti e note non ancora importati).
SOGLIA_EXCEL_RECENTE_NS = 5_000_000_000

LARGHEZZE_COLONNE = {
    "codice": 9, "studente": 22,
    "errori": 38, "omissioni": 38, "punti_di_forza": 38,
    "feedback_proposto": 42, "feedback_finale": 42, "incertezza": 11,
    "voto_proposto_ia": 10, "motivazione_voto": 38,
    "voto_docente": 11, "decisione_docente": 17, "note_docente": 30,
}

CAMPI_RISPOSTA = ["errori", "omissioni", "punti_di_forza", "feedback_proposto", "incertezza"]
CAMPI_TABELLA = [
    "codice", "studente",
    "errori", "omissioni", "punti_di_forza", "feedback_proposto", "feedback_finale", "incertezza",
    "voto_proposto_ia", "motivazione_voto",
    "voto_docente", "decisione_docente", "note_docente",
]
NESSUNA_RISPOSTA = "NESSUN ESITO DALLA RISPOSTA"
PREFISSO_BACKUP_TABELLA = f"{Path(FILE_VALUTAZIONI).stem}_"
BLOCCO_GRAFICO = "\u2588"
MAX_LUNGHEZZA_CELLA = 4000
MAX_DIMENSIONE_RISPOSTA = 2_000_000  # oltre: la risposta viene troncata (difesa da file enormi)
# Include marcatori bidirezionali e caratteri invisibili: possono nascondere il testo reale in Excel.
_RE_CONTROLLO = re.compile(
    r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f\u061c\u200b-\u200f\u202a-\u202e\u2060-\u2069\ufeff]")
_RE_VOTO_NUMERICO = re.compile(r"^\d+(?:\.\d+)?$")


def _pulisci(testo):
    """Rimuove caratteri di controllo e bidirezionali, compatta spazi e limita celle enormi."""
    testo = _RE_CONTROLLO.sub(" ", testo or "")
    testo = " ".join(testo.split())
    if len(testo) > MAX_LUNGHEZZA_CELLA:
        testo = testo[:MAX_LUNGHEZZA_CELLA].rstrip() + " [...]"
    return testo


def _voto_numerico(valore):
    """Voto 0-10 come numero (accetta virgola, punto e '/10'); None se assente o non valido."""
    testo = _ripristina_cella(valore).strip().lower()
    if not testo or testo in ("nessuno", "nessuna", "n/d", "-"):
        return None
    numero = testo.replace(",", ".")
    if numero.endswith("/10"):
        numero = numero[:-3].strip()
    if not _RE_VOTO_NUMERICO.fullmatch(numero):
        return None
    try:
        numero_float = float(numero)
    except ValueError:
        return None
    return numero_float if 0 <= numero_float <= 10 else None


def _formatta_voto(valore):
    return f"{round(valore, 2):g}".replace(".", ",")


def _normalizza_voto(valore):
    """Accetta solo numeri 0-10 (virgola o punto, anche '/10') oppure 'nessuno'."""
    testo = _pulisci(valore)
    if not testo or testo.lower() in ("nessuno", "nessuna", "n/d", "-"):
        return ""
    numero = testo.replace(",", ".")
    if numero.endswith("/10"):
        numero = numero[:-3].strip()
    if not _RE_VOTO_NUMERICO.fullmatch(numero):
        return testo[:40]  # testo breve: verra' comunque neutralizzato per Excel
    try:
        valore_numerico = float(numero)
    except ValueError:
        return testo[:40]
    if not 0 <= valore_numerico <= 10:
        return ""
    return _formatta_voto(valore_numerico)


def leggi_mappa(percorso):
    righe = []
    for r in leggi_righe_csv(percorso):
        codice = (r.get("codice") or "").strip().upper()
        if codice and codice_valido(codice):
            righe.append({
                "codice": codice,
                "studente": (r.get("studente") or "").strip(),
                "file_originale": (r.get("file_originale") or "").strip(),
            })
    return righe


def _celle(riga):
    """Divide una riga della risposta: '|' (markdown) oppure ';' rispettando le virgolette."""
    riga = riga.strip().lstrip("\ufeff")
    if not riga or riga.startswith("```"):
        return []
    if "|" in riga:
        return [cella.strip() for cella in riga.strip("|").split("|")]
    if ";" in riga:
        try:
            return [cella.strip() for cella in next(csv.reader(io.StringIO(riga), delimiter=";"))]
        except (csv.Error, StopIteration):
            return [cella.strip() for cella in riga.split(";")]
    return [riga]


def estrai_esiti(percorso, codici_validi):
    """Righe della risposta dell'agente, indicizzate per codice.

    Restituisce (esiti, sconosciute, duplicati). duplicati elenca i codici presenti
    piu' di una volta: per ognuno resta solo l'ultima riga, quindi il docente deve saperlo.
    """
    esiti, sconosciute, duplicati = {}, [], set()
    voti_fuori = []
    # Lettura limitata: un file enorme non viene caricato per intero in memoria.
    with percorso.open("rb") as file:
        dati = file.read(MAX_DIMENSIONE_RISPOSTA + 1)
    if len(dati) > MAX_DIMENSIONE_RISPOSTA:
        # taglia sull'ultimo carattere di newline utile per non spezzare una riga a meta'
        dati = dati[:MAX_DIMENSIONE_RISPOSTA]
        taglio = dati.rfind(b"\n")
        if taglio > 0:
            dati = dati[:taglio]
    testo_risposta = dati.decode("utf-8-sig", errors="replace")
    for riga in testo_risposta.splitlines():
        celle = _celle(riga)
        if not celle:
            continue
        codice = celle[0].strip("*`\"' ").upper()
        if codice not in codici_validi:
            if codice_valido(codice):
                sconosciute.append(codice)
            continue
        valori = [c.strip().strip("\"'`") for c in celle[1:]]
        esito = {campo: _pulisci(valori[i] if i < len(valori) else "")
                 for i, campo in enumerate(CAMPI_RISPOSTA)}
        voto_originale = (valori[5] if len(valori) > 5 else "").strip()
        esito["voto_proposto"] = _normalizza_voto(voto_originale)
        if (voto_originale and esito["voto_proposto"] == ""
                and voto_originale.lower() not in ("nessuno", "nessuna", "n/d", "-")):
            voti_fuori.append(codice)
        esito["motivazione_voto"] = _pulisci(valori[6] if len(valori) > 6 else "")
        if codice in esiti:
            duplicati.add(codice)
        esiti[codice] = esito
    return esiti, sorted(set(sconosciute)), sorted(duplicati), sorted(set(voti_fuori))


def _righe_tabella(mappa, esiti, precedenti=None):
    """Righe della tabella (ordinate per studente) e prove senza esito.

    precedenti (opzionale) e' {codice: riga}: i valori del docente (voto, decisione, note)
    vengono conservati quando la tabella viene ricalcolata su una nuova risposta dell'IA.
    """
    mancanti, righe = [], []
    ordinate = sorted(mappa, key=lambda r: (r["studente"].upper(), r["codice"]))
    for riga in ordinate:
        esito = esiti.get(riga["codice"])
        if esito is None:
            mancanti.append(riga)
            esito = dict.fromkeys(CAMPI_RISPOSTA, NESSUNA_RISPOSTA)
            esito.update(voto_proposto="", motivazione_voto="")
        uscita = {
            "codice": riga["codice"],
            "studente": riga["studente"],
            "errori": esito["errori"],
            "omissioni": esito["omissioni"],
            "punti_di_forza": esito["punti_di_forza"],
            "feedback_proposto": esito["feedback_proposto"],
            "feedback_finale": esito["feedback_proposto"],  # il docente lo modifica o conferma
            "incertezza": esito["incertezza"],
            "voto_proposto_ia": esito.get("voto_proposto", ""),
            "motivazione_voto": esito.get("motivazione_voto", ""),
            "voto_docente": "",
            "decisione_docente": "",
            "note_docente": "",
        }
        if precedenti:
            vecchia = precedenti.get(riga["codice"], {})
            for campo in COLONNE_DOCENTE:
                uscita[campo] = (vecchia.get(campo) or "").strip()
            finale = (vecchia.get("feedback_finale") or "").strip()
            proposto = (vecchia.get("feedback_proposto") or "").strip()
            if finale and finale != proposto:
                # il docente aveva personalizzato il feedback: lo conserviamo
                uscita["feedback_finale"] = finale
        righe.append(uscita)
    return righe, mancanti


def _scrivi_tabelle(percorso_csv, percorso_xlsx, mappa, esiti, precedenti=None):
    """Scrive CSV e XLSX dalle stesse righe (un solo calcolo della tabella)."""
    righe, mancanti = _righe_tabella(mappa, esiti, precedenti)
    scrivi_righe_csv(percorso_csv, CAMPI_TABELLA, righe)
    scrivi_xlsx(percorso_xlsx, CAMPI_TABELLA, righe, LARGHEZZE_COLONNE, nome_foglio="Valutazioni")
    return mancanti


def _pota_backup(cartella, massimo=MAX_BACKUP, prefissi=None):
    """Mantiene solo i backup piu' recenti, per non far crescere la cartella all'infinito.

    Con prefissi (es. ("NON_CONDIVIDERE_valutazioni_da_confermare_",)) ruota solo i file
    che iniziano con quei prefissi: i backup della mappa e delle tabelle condividono backup/.
    """
    pota_backup(cartella, massimo, prefissi=prefissi)


def _backup_tabella(percorsi):
    """Prima di sovrascrivere, salva in backup/ una copia con data e ora dei file esistenti."""
    creati = []
    prefissi_per_cartella = {}
    marca = datetime.now().astimezone().strftime("%Y%m%d-%H%M%S-%f")
    for percorso in percorsi:
        percorso = Path(percorso)
        if percorso.exists():
            cartella = percorso.parent / CARTELLA_BACKUP
            cartella.mkdir(parents=True, exist_ok=True)
            base_nome = f"{percorso.stem}_{marca}"
            destinazione = cartella / f"{base_nome}{percorso.suffix}"
            contatore = 1
            while destinazione.exists():
                destinazione = cartella / f"{base_nome}_{contatore}{percorso.suffix}"
                contatore += 1
            # copyfile (non copy2): la data del backup deve essere "adesso", cosi' la
            # rotazione ordina correttamente per eta' reale dei salvataggi
            shutil.copyfile(percorso, destinazione)
            creati.append(destinazione)
            prefissi_per_cartella.setdefault(cartella, set()).add(f"{percorso.stem}_")
    for cartella, prefissi in prefissi_per_cartella.items():
        _pota_backup(cartella, prefissi=tuple(sorted(prefissi)))
    return creati


def elenco_backup_tabella(uscita):
    """Backup CSV della tabella trovati in backup/, dal piu' recente al piu' vecchio."""
    cartella = Path(uscita) / CARTELLA_BACKUP
    try:
        voci = [
            voce for voce in cartella.iterdir()
            if not voce.is_symlink() and voce.is_file()
            and voce.suffix.lower() == ".csv"
            and voce.name.startswith(PREFISSO_BACKUP_TABELLA)
        ]
    except OSError:
        return []

    def _data(percorso):
        try:
            return percorso.stat().st_mtime
        except OSError:
            return 0.0

    return sorted(voci, key=_data, reverse=True)


def _backup_xlsx(backup_csv):
    """Il file .xlsx abbinato a un backup CSV, se e' un file regolare nella stessa cartella."""
    candidato = backup_csv.with_suffix(".xlsx")
    try:
        if not candidato.is_symlink() and candidato.is_file() and candidato.parent == backup_csv.parent:
            return candidato
    except OSError:
        pass
    return None


def _risolvi_backup_tabella(uscita, backup_csv):
    """Percorso risolto di un backup valido della tabella (dentro backup/), altrimenti errore."""
    uscita = Path(uscita)
    backup_csv = Path(backup_csv)
    cartella_backup = uscita / CARTELLA_BACKUP
    try:
        cartella_risolta = cartella_backup.resolve(strict=True)
        backup_risolto = backup_csv.resolve(strict=True)
    except (OSError, RuntimeError) as errore:
        raise RuntimeError(f"Backup non trovato o non leggibile: {backup_csv}") from errore
    if (backup_csv.is_symlink() or backup_risolto.parent != cartella_risolta
            or not backup_risolto.is_file()
            or backup_risolto.suffix.lower() != ".csv"
            or not backup_risolto.name.startswith(PREFISSO_BACKUP_TABELLA)):
        raise RuntimeError("Il file scelto non e' un backup della tabella del programma.")
    return backup_risolto


def ripristina_backup_tabella(uscita, backup_csv):
    """Ripristina la tabella da un backup in backup/, salvando prima l'attuale in backup/."""
    uscita = Path(uscita)
    backup_risolto = _risolvi_backup_tabella(uscita, backup_csv)
    dati_csv = leggi_bytes_limitato(backup_risolto, MAX_FILE_CSV, "backup tabella")
    percorso_xlsx_backup = _backup_xlsx(backup_risolto)
    dati_xlsx = (leggi_bytes_limitato(percorso_xlsx_backup, MAX_FILE_CSV, "backup Excel")
                 if percorso_xlsx_backup is not None else None)
    destinazione_csv = uscita / FILE_VALUTAZIONI
    destinazione_xlsx = uscita / FILE_VALUTAZIONI_XLSX
    creati = _backup_tabella([destinazione_csv, destinazione_xlsx])
    scrivi_bytes_sicuro(destinazione_csv, dati_csv)
    if dati_xlsx is not None:
        scrivi_bytes_sicuro(destinazione_xlsx, dati_xlsx)
    else:
        with contextlib.suppress(OSError):
            destinazione_xlsx.unlink()
    return {
        "ripristinato": destinazione_csv,
        "xlsx": destinazione_xlsx if dati_xlsx is not None else None,
        "backup_scelto": backup_risolto,
        "backup_corrente": creati,
    }


def _testo_da_excel(valore):
    """Testo di una cella Excel pronto per il CSV: a capo normalizzati, senza controlli."""
    testo = _RE_CONTROLLO.sub(" ", str(valore or "")).replace("\r\n", "\n").replace("\r", "\n")
    testo = "\n".join(riga.rstrip() for riga in testo.split("\n")).strip()
    if len(testo) > MAX_LUNGHEZZA_CELLA:
        testo = testo[:MAX_LUNGHEZZA_CELLA].rstrip() + " [...]"
    return testo


def tabella_excel_piu_recente(uscita):
    """True se l'Excel della tabella e' stato salvato dopo il CSV: ci sono modifiche da importare."""
    uscita = Path(uscita)
    try:
        stato_csv = (uscita / FILE_VALUTAZIONI).stat()
        stato_xlsx = (uscita / FILE_VALUTAZIONI_XLSX).stat()
    except OSError:
        return False
    return stato_xlsx.st_mtime_ns - stato_csv.st_mtime_ns > SOGLIA_EXCEL_RECENTE_NS


def importa_modifiche_tabella(uscita, percorso_xlsx=None):
    """Riporta nella tabella CSV i valori che il docente ha compilato nel file Excel.

    Il CSV resta la tabella letta dal programma (elenco, statistiche, schede, registro);
    Excel e' il modo piu' comodo di compilare. Si importano solo le colonne del docente
    (voto, decisione, note) e il feedback_finale; una cella vuota nell'Excel non cancella
    un valore gia' presente nel CSV. Prima di scrivere, la tabella attuale va in backup/.
    Restituisce un riepilogo con le modifiche fatte.
    """
    uscita = Path(uscita)
    tabella = uscita / FILE_VALUTAZIONI
    if not tabella.is_file():
        raise FileNotFoundError(f"Tabella non trovata: {tabella}")
    excel_percorso = Path(percorso_xlsx) if percorso_xlsx else uscita / FILE_VALUTAZIONI_XLSX
    if not excel_percorso.is_file():
        raise FileNotFoundError(
            f"File Excel della tabella non trovato: {excel_percorso}. "
            "Apri la tabella con Excel, compila e salva, poi riprova.")
    campi_excel, righe_excel = leggi_xlsx(excel_percorso)
    if "codice" not in campi_excel:
        raise RuntimeError(
            "Il file Excel non contiene la colonna 'codice': non sembra la tabella del programma.")
    campi = [campo for campo in COLONNE_IMPORTABILI if campo in campi_excel]
    righe_csv = leggi_righe_csv(tabella)
    per_codice = {}
    for riga in righe_csv:
        codice = (riga.get("codice") or "").strip().upper()
        if codice:
            per_codice[codice] = riga
    modifiche = 0
    codici_modificati = set()
    sconosciuti = []
    for riga_excel in righe_excel:
        codice = (riga_excel.get("codice") or "").strip().upper()
        if not codice_valido(codice):
            continue
        riga_csv = per_codice.get(codice)
        if riga_csv is None:
            if codice not in sconosciuti:
                sconosciuti.append(codice)
            continue
        for campo in campi:
            nuovo = _testo_da_excel(riga_excel.get(campo))
            if not nuovo:
                continue  # cella vuota: non cancella il valore presente nel CSV
            if campo == "voto_docente":
                # Excel scrive i numeri con il punto ("6.5"): torna al formato italiano.
                normale = _normalizza_voto(nuovo)
                nuovo = normale or nuovo[:40]
            attuale = _ripristina_cella(riga_csv.get(campo)).strip()
            if nuovo == attuale:
                continue
            riga_csv[campo] = nuovo
            modifiche += 1
            codici_modificati.add(codice)
    backup = []
    if modifiche:
        backup = _backup_tabella([tabella])
        scrivi_righe_csv(tabella, CAMPI_TABELLA, righe_csv)
    return {
        "modificate": modifiche,
        "righe_modificate": len(codici_modificati),
        "campi": campi,
        "righe_excel": len(righe_excel),
        "sconosciuti": sorted(sconosciuti),
        "backup": backup,
        "tabella": tabella,
    }


def annulla_importazione(uscita, backup_csv):
    """Riporta la tabella CSV allo stato precedente l'ultima importazione da Excel.

    Il file Excel non viene toccato (resta quello compilato dal docente): viene ripristinato
    solo il CSV letto dal programma, dopo aver salvato in backup/ la tabella attuale.
    """
    uscita = Path(uscita)
    backup_risolto = _risolvi_backup_tabella(uscita, backup_csv)
    dati_csv = leggi_bytes_limitato(backup_risolto, MAX_FILE_CSV, "backup tabella")
    destinazione = uscita / FILE_VALUTAZIONI
    creati = _backup_tabella([destinazione])
    scrivi_bytes_sicuro(destinazione, dati_csv)
    return {
        "ripristinato": destinazione,
        "backup_scelto": backup_risolto,
        "backup_corrente": creati,
    }


def _conta_conservati(mappa, precedenti):
    """Quante righe conservano valori del docente (voti/note) e feedback personalizzati."""
    docenti = feedback = 0
    for riga in mappa:
        vecchia = precedenti.get(riga["codice"])
        if not vecchia:
            continue
        if any((vecchia.get(campo) or "").strip() for campo in COLONNE_DOCENTE):
            docenti += 1
        finale = (vecchia.get("feedback_finale") or "").strip()
        proposto = (vecchia.get("feedback_proposto") or "").strip()
        if finale and finale != proposto:
            feedback += 1
    return docenti, feedback


def esegui_trascodifica(risposta, lotto="uscita-classe", uscita=None):
    """Incrocia la risposta dell'agente con la mappa e scrive la tabella del docente."""
    lotto_dir = Path(lotto)
    percorso_mappa = lotto_dir / FILE_MAPPA
    if not percorso_mappa.is_file():
        raise FileNotFoundError(f"Mappa non trovata: {percorso_mappa}. Esegui prima lotto.py.")
    percorso_risposta = Path(risposta)
    if not percorso_risposta.is_file():
        raise FileNotFoundError(f"Risposta dell'agente non trovata: {percorso_risposta}")
    try:
        risposta_troncata = percorso_risposta.stat().st_size > MAX_DIMENSIONE_RISPOSTA
    except OSError:
        risposta_troncata = False

    mappa = leggi_mappa(percorso_mappa)
    codici_validi = {riga["codice"] for riga in mappa}
    esiti, sconosciute, duplicati, voti_fuori = estrai_esiti(percorso_risposta, codici_validi)
    percorso_uscita = Path(uscita) if uscita else lotto_dir / FILE_VALUTAZIONI
    percorso_xlsx = percorso_uscita.with_suffix(".xlsx")

    precedenti = {}
    if percorso_uscita.exists():
        for riga in leggi_righe_csv(percorso_uscita):
            codice = (riga.get("codice") or "").strip().upper()
            if codice:
                precedenti[codice] = riga
    conservati, feedback_conservati = _conta_conservati(mappa, precedenti)
    backup = _backup_tabella([percorso_uscita, percorso_xlsx])

    mancanti = _scrivi_tabelle(percorso_uscita, percorso_xlsx, mappa, esiti, precedenti)
    avviso_voto = ""
    if bundle_chiede_voto(lotto_dir / FILE_BUNDLE) and not any(
            esito.get("voto_proposto") for esito in esiti.values()):
        avviso_voto = ("Il file per l'IA chiedeva la proposta di voto, ma la risposta non contiene "
                       "voto_proposto/motivazione_voto: chiedila di nuovo all'IA includendo le "
                       "ultime due colonne, oppure compila direttamente voto_docente.")
    return {
        "mappa": mappa,
        "esiti": len(esiti),
        "sconosciute": sconosciute,
        "duplicati": duplicati,
        "voti_fuori": voti_fuori,
        "mancanti": mancanti,
        "uscita": percorso_uscita,
        "uscita_xlsx": percorso_xlsx,
        "avviso_voto": avviso_voto,
        "conservati": conservati,
        "feedback_conservati": feedback_conservati,
        "backup": backup,
        "risposta_troncata": risposta_troncata,
    }


def _codice_sicuro_file(codice):
    """Parte di nome file ricavata dal codice: mai caratteri di percorso o separatori."""
    pulito = re.sub(r"[^0-9A-Za-z]+", "", str(codice or ""))[:20]
    return pulito or "PROVA"


def _nome_file_sicuro(testo, codice):
    """Nome file ricavato dallo studente, senza caratteri problematici e non troppo lungo."""
    pulito = re.sub(r"[^0-9A-Za-zÀ-ÖØ-öø-ÿ' _-]+", "_", testo or "").strip(" ._")
    pulito = pulito[:80].rstrip(" ._")
    if not pulito or pulito.upper() == "DA_ABBINARE":
        return f"DA_ABBINARE_{_codice_sicuro_file(codice)}"
    if pulito.upper() in NOMI_RISERVATI_WINDOWS:
        return f"_{pulito}"
    return pulito


def _ripristina_cella(valore):
    """Toglie l'apostrofo di protezione CSV, per l'uso in testo semplice."""
    valore = (valore or "").strip()
    if valore.startswith("'"):
        resto = valore[1:]
        if resto[:1] in ("\t", "\r") or resto.lstrip()[:1] in ("=", "+", "-", "@"):
            return resto
    return valore


MARCATORE_SCHEDA_HTML = "<!-- scheda-feedback:Prove anonimizzate -->"
FILE_INDICE_FEEDBACK = "indice.html"
_CSS_SCHEDA = (
    "body{font-family:Segoe UI,Arial,sans-serif;max-width:760px;margin:24px auto;padding:0 16px;"
    "background:#F2F0E9;color:#1B2422;line-height:1.55;}"
    "h1{font-size:20px;color:#0D262B;border-bottom:3px solid #C08A2E;padding-bottom:6px;}"
    ".meta{color:#5E675F;font-size:13px;}"
    ".feedback{background:#FFFFFF;border:1px solid #DCE1DA;padding:14px 16px;"
    "white-space:pre-wrap;}"
    ".voto{font-weight:600;font-size:16px;color:#0D262B;}"
    "footer{margin-top:20px;color:#5E675F;font-size:12px;}"
    "@media print{body{background:#FFFFFF;margin:0;max-width:none;}}"
)
_CSS_INDICE = (
    "body{font-family:Segoe UI,Arial,sans-serif;max-width:900px;margin:24px auto;padding:0 16px;"
    "background:#F2F0E9;color:#1B2422;}"
    "h1{font-size:20px;color:#0D262B;border-bottom:3px solid #C08A2E;padding-bottom:6px;}"
    ".meta{color:#5E675F;font-size:13px;}"
    "table{border-collapse:collapse;width:100%;background:#FFFFFF;font-size:14px;}"
    "th{background:#0D262B;color:#FFFFFF;text-align:left;padding:7px 9px;}"
    "td{border-bottom:1px solid #DCE1DA;padding:6px 9px;}"
    "tr:nth-child(even) td{background:#F8F6EF;}"
    "a{color:#1F5A63;}"
    "footer{margin-top:18px;color:#5E675F;font-size:12px;}"
    "@media print{body{background:#FFFFFF;margin:0;max-width:none;}}"
)


def _scheda_html(studente, codice, feedback, voto):
    """Scheda di feedback stampabile in HTML (stessi dati del .txt)."""
    data = datetime.now().astimezone().strftime("%d/%m/%Y")
    titolo = escape(f"Scheda di feedback - {studente or 'studente'}")
    voto_html = f"<p class='voto'>Voto: {escape(voto)}</p>\n" if voto else ""
    return (
        "<!DOCTYPE html>\n"
        f"{MARCATORE_SCHEDA_HTML}\n"
        "<html lang='it'><head><meta charset='utf-8'>"
        "<meta name='viewport' content='width=device-width, initial-scale=1'>"
        f"<title>{titolo}</title><style>{_CSS_SCHEDA}</style></head><body>"
        "<h1>Scheda di feedback</h1>"
        f"<p class='meta'>Studente: <strong>{escape(studente or 'studente')}</strong>"
        f" - Codice {escape(codice)} - {data}</p>"
        f"<div class='feedback'>{escape(feedback)}</div>\n"
        f"{voto_html}"
        f"<footer>Documento locale - Prove anonimizzate v{VERSIONE} - non condividere.</footer>"
        "</body></html>\n")


def _indice_schede_html(voci):
    """Indice stampabile delle schede di feedback (collegamenti relativi ai file)."""
    ordinate = sorted(voci, key=lambda voce: (voce["studente"].casefold(), voce["codice"]))
    righe = []
    for voce in ordinate:
        collegamento = quote(voce["scheda"], safe="")
        collegamento_testo = quote(voce["testo"], safe="")
        righe.append(
            f"<tr><td>{escape(voce['studente'] or 'studente')}</td>"
            f"<td>{escape(voce['codice'])}</td><td>{escape(voce['voto'] or '')}</td>"
            f"<td><a href=\"{collegamento}\">scheda</a> - "
            f"<a href=\"{collegamento_testo}\">testo</a></td></tr>")
    if not righe:
        righe.append("<tr><td colspan='4'>Nessuna scheda: compila feedback_finale nella tabella."
                     "</td></tr>")
    data = datetime.now().astimezone().strftime("%d/%m/%Y %H:%M")
    return (
        "<!DOCTYPE html><html lang='it'><head><meta charset='utf-8'>"
        "<meta name='viewport' content='width=device-width, initial-scale=1'>"
        f"<title>Schede di feedback</title><style>{_CSS_INDICE}</style></head><body>"
        "<h1>Schede di feedback</h1>"
        f"<p class='meta'>Generate il {data} - {len(ordinate)} schede - "
        "contengono nomi degli studenti: restano in locale.</p>"
        "<table><thead><tr><th>Studente</th><th>Codice</th><th>Voto</th><th>Scheda</th></tr>"
        f"</thead><tbody>{''.join(righe)}</tbody></table>"
        f"<footer>Prove anonimizzate v{VERSIONE} - documento locale.</footer>"
        "</body></html>\n")


def esporta_feedback(tabella, cartella=None):
    """Crea una scheda per studente (testo .txt e HTML stampabile) con feedback e voto.

    Scrive anche `indice.html` con i collegamenti alle schede. I file di studenti non piu'
    presenti in tabella vengono rimossi (solo quelli generati dal programma).
    """
    tabella = Path(tabella)
    if not tabella.exists():
        raise FileNotFoundError(f"Tabella non trovata: {tabella}")
    destinazione = Path(cartella) if cartella else tabella.parent / CARTELLA_FEEDBACK
    destinazione.mkdir(parents=True, exist_ok=True)
    creati, creati_html, usati, voci = [], [], set(), []
    for riga in leggi_righe_csv(tabella):
        feedback = _ripristina_cella(riga.get("feedback_finale"))
        if not feedback:
            continue
        codice = (riga.get("codice") or "").strip() or "PROVA"
        codice_sicuro = _codice_sicuro_file(codice)
        studente = " ".join((riga.get("studente") or "").split())
        base_nome = _nome_file_sicuro(studente, codice)
        nome = base_nome
        contatore = 1
        while nome.lower() in usati:
            nome = (f"{base_nome}_{codice_sicuro}" if contatore == 1
                    else f"{base_nome}_{codice_sicuro}_{contatore}")
            contatore += 1
        usati.add(nome.lower())
        percorso = destinazione / f"{nome}.txt"
        voto = _ripristina_cella(riga.get("voto_docente"))
        righe = [f"Scheda di feedback - {studente or 'studente'}", "", feedback]
        if voto:
            righe += ["", f"Voto: {voto}"]
        scrivi_testo_sicuro(percorso, "\n".join(righe) + "\n")
        percorso_html = destinazione / f"{nome}.html"
        scrivi_testo_sicuro(percorso_html, _scheda_html(studente, codice, feedback, voto))
        creati.append(percorso)
        creati_html.append(percorso_html)
        voci.append({"studente": studente, "codice": codice, "voto": voto,
                     "scheda": percorso_html.name, "testo": percorso.name})
    nomi_attuali = ({p.name.lower() for p in creati}
                    | {p.name.lower() for p in creati_html}
                    | {FILE_INDICE_FEEDBACK.lower()})
    rimossi = _rimuovi_schede_orfane(destinazione, nomi_attuali)
    indice = destinazione / FILE_INDICE_FEEDBACK
    scrivi_testo_sicuro(indice, _indice_schede_html(voci))
    return {"cartella": destinazione, "creati": len(creati), "file": creati,
            "file_html": creati_html, "indice": indice, "rimossi": rimossi}


def _rimuovi_schede_orfane(cartella, nomi_attuali):
    """Elimina le schede generate in precedenza per studenti non piu' in tabella.

    Toca solo i file con l'intestazione o il marcatore generati da questo programma:
    eventuali file aggiunti a mano nella cartella restano intatti.
    """
    rimossi = 0
    try:
        voci = list(cartella.iterdir())
    except OSError:
        return 0
    for percorso in voci:
        try:
            if (percorso.name.lower() in nomi_attuali
                    or percorso.is_symlink() or not percorso.is_file()):
                continue
            suffisso = percorso.suffix.lower()
            if suffisso not in (".txt", ".html"):
                continue
            with percorso.open("rb") as file:
                inizio = file.read(160)
        except OSError:
            continue
        if suffisso == ".txt":
            generato = inizio.startswith(b"Scheda di feedback - ")
        else:
            generato = MARCATORE_SCHEDA_HTML.encode("utf-8") in inizio
        if not generato:
            continue
        try:
            percorso.unlink()
            rimossi += 1
        except OSError:
            pass
    return rimossi


CAMPI_REGISTRO = ["studente", "codice", "voto_proposto_ia", "voto_docente",
                  "decisione_docente", "note_docente"]


def _righe_registro(tabella):
    """Righe compilate del registro (ordinate per studente), condivise da CSV/XLSX/HTML."""
    righe = []
    for riga in leggi_righe_csv(tabella):
        voce = {
            "studente": " ".join((riga.get("studente") or "").split()),
            "codice": (riga.get("codice") or "").strip(),
            "voto_proposto_ia": _ripristina_cella(riga.get("voto_proposto_ia")).strip(),
            "voto_docente": _ripristina_cella(riga.get("voto_docente")).strip(),
            "decisione_docente": _ripristina_cella(riga.get("decisione_docente")).strip(),
            "note_docente": _ripristina_cella(riga.get("note_docente")).strip(),
        }
        if not (voce["voto_docente"] or voce["decisione_docente"] or voce["note_docente"]):
            continue
        righe.append(voce)
    righe.sort(key=lambda voce: (voce["studente"].casefold(), voce["codice"]))
    return righe


def _registro_html(righe, campi, con_nomi):
    """Registro voti stampabile in HTML (stessi dati del CSV)."""
    intestazione = "".join(f"<th>{escape(campo)}</th>" for campo in campi)
    corpo = "\n".join(
        "<tr>" + "".join(f"<td>{escape(str(voce.get(campo, '')))}</td>" for campo in campi)
        + "</tr>" for voce in righe)
    if not righe:
        corpo = f"<tr><td colspan='{len(campi)}'>Nessuna riga compilata dal docente.</td></tr>"
    nota = ("Contiene nomi e voti: resta in locale, non condividerlo." if con_nomi
            else "Registro anonimo: contiene solo i codici (nessun nome).")
    return (
        "<!DOCTYPE html><html lang='it'><head><meta charset='utf-8'>"
        "<meta name='viewport' content='width=device-width, initial-scale=1'>"
        "<title>Registro voti</title><style>"
        "body{font-family:Segoe UI,Arial,sans-serif;max-width:1000px;margin:24px auto;"
        "padding:0 16px;background:#F2F0E9;color:#1B2422;}"
        "h1{font-size:20px;color:#0D262B;border-bottom:3px solid #C08A2E;padding-bottom:6px;}"
        "table{border-collapse:collapse;width:100%;background:#FFFFFF;font-size:13px;}"
        "th{background:#0D262B;color:#FFFFFF;text-align:left;padding:7px 9px;}"
        "td{border-bottom:1px solid #DCE1DA;padding:6px 9px;}"
        "tr:nth-child(even) td{background:#F8F6EF;}"
        "footer{margin-top:18px;color:#5E675F;font-size:12px;}"
        "@media print{body{background:#FFFFFF;margin:0;max-width:none;}}"
        "</style></head><body>"
        f"<h1>Registro voti</h1>"
        f"<p>{nota} - generato il {datetime.now().astimezone().strftime('%d/%m/%Y %H:%M')}.</p>"
        f"<table><thead><tr>{intestazione}</tr></thead><tbody>{corpo}</tbody></table>"
        f"<footer>Prove anonimizzate v{VERSIONE} - {len(righe)} righe nel registro.</footer>"
        "</body></html>")


def esporta_registro(uscita, con_nomi=True):
    """Esporta in CSV, XLSX e HTML il registro delle sole righe compilate dal docente.

    con_nomi=False produce un registro anonimo (solo codici), utile per condividerlo
    senza dati personali. I file restano in locale (prefisso NON_CONDIVIDERE).
    """
    uscita = Path(uscita)
    tabella = uscita / FILE_VALUTAZIONI
    if not tabella.is_file():
        raise FileNotFoundError(f"Tabella non trovata: {tabella}")
    righe = _righe_registro(tabella)
    campi = list(CAMPI_REGISTRO if con_nomi else CAMPI_REGISTRO[1:])
    percorso_csv = uscita / (FILE_REGISTRO if con_nomi else FILE_REGISTRO_ANONIMO)
    percorso_xlsx = uscita / (FILE_REGISTRO_XLSX if con_nomi else FILE_REGISTRO_ANONIMO_XLSX)
    percorso_html = uscita / (FILE_REGISTRO_HTML if con_nomi else FILE_REGISTRO_ANONIMO_HTML)
    scrivi_righe_csv(percorso_csv, campi, righe)
    scrivi_xlsx(percorso_xlsx, campi, righe, LARGHEZZE_COLONNE, nome_foglio="Registro")
    scrivi_testo_sicuro(percorso_html, _registro_html(righe, campi, con_nomi))
    return {"csv": percorso_csv, "xlsx": percorso_xlsx, "html": percorso_html,
            "righe": len(righe), "con_nomi": con_nomi}


def riepilogo_tabella(righe):
    """Conteggi e statistiche della tabella per anteprima e barra di stato."""
    riepilogo = {
        "righe": len(righe),
        "con_voto_docente": 0,
        "con_voto_ia": 0,
        "con_decisione": 0,
        "con_note": 0,
        "con_feedback": 0,
        "voti_docente": [],
        "voti_ia": [],
        "voti_docente_non_validi": 0,
        "voti_ia_non_validi": 0,
        "confermati": 0,
        "modificati": 0,
        "decisione_senza_voto": 0,
        "voto_senza_decisione": 0,
    }
    for riga in righe:
        # Ogni cella viene ripristinata una sola volta: i valori servono a piu' conteggi.
        grezzo_docente = _ripristina_cella(riga.get("voto_docente")).strip()
        grezzo_ia = _ripristina_cella(riga.get("voto_proposto_ia")).strip()
        ha_decisione = bool(_ripristina_cella(riga.get("decisione_docente")).strip())
        docente = _voto_numerico(grezzo_docente) if grezzo_docente else None
        ia = _voto_numerico(grezzo_ia) if grezzo_ia else None
        if grezzo_docente:
            riepilogo["con_voto_docente"] += 1
            if docente is None:
                riepilogo["voti_docente_non_validi"] += 1
            else:
                riepilogo["voti_docente"].append(docente)
        if grezzo_ia:
            riepilogo["con_voto_ia"] += 1
            if ia is None:
                riepilogo["voti_ia_non_validi"] += 1
            else:
                riepilogo["voti_ia"].append(ia)
        if docente is not None and ia is not None:
            if round(docente, 2) == round(ia, 2):
                riepilogo["confermati"] += 1
            else:
                riepilogo["modificati"] += 1
        if ha_decisione:
            riepilogo["con_decisione"] += 1
            if not grezzo_docente:
                riepilogo["decisione_senza_voto"] += 1
        elif grezzo_docente:
            riepilogo["voto_senza_decisione"] += 1
        if _ripristina_cella(riga.get("note_docente")).strip():
            riepilogo["con_note"] += 1
        if _ripristina_cella(riga.get("feedback_finale")).strip():
            riepilogo["con_feedback"] += 1
    return riepilogo


def _righe_riepilogo(riepilogo):
    """Righe leggibili con medie, distribuzione dei voti e stato di compilazione."""
    righe = []
    voti_docente = riepilogo["voti_docente"]
    if voti_docente:
        media = sum(voti_docente) / len(voti_docente)
        riga = (f"Voti docente (validi {len(voti_docente)}): media {_formatta_voto(media)}, "
                f"min {_formatta_voto(min(voti_docente))}, max {_formatta_voto(max(voti_docente))}")
        if riepilogo["voti_docente_non_validi"]:
            riga += f"; {riepilogo['voti_docente_non_validi']} non validi"
        righe.append(riga + ".")
        gruppi = {}
        for voto in voti_docente:
            gruppi[voto] = gruppi.get(voto, 0) + 1
        massimo = max(gruppi.values())
        barre = []
        for voto in sorted(gruppi):
            blocchi = max(1, round(gruppi[voto] / massimo * 12))
            barre.append(f"{_formatta_voto(voto)}: {BLOCCO_GRAFICO * blocchi} {gruppi[voto]}")
        righe.append("Distribuzione voti docente: " + " | ".join(barre) + ".")
    elif riepilogo["voti_docente_non_validi"]:
        righe.append(f"Voti docente non validi: {riepilogo['voti_docente_non_validi']}.")

    voti_ia = riepilogo["voti_ia"]
    if voti_ia:
        riga_ia = (f"Proposte IA: {len(voti_ia)} con voto, "
                   f"media {_formatta_voto(sum(voti_ia) / len(voti_ia))}")
        if riepilogo["voti_ia_non_validi"]:
            riga_ia += f", {riepilogo['voti_ia_non_validi']} non valide"
        righe.append(riga_ia + ".")
    if riepilogo["con_voto_docente"] or voti_ia:
        confrontabili = riepilogo["confermati"] + riepilogo["modificati"]
        senza = riepilogo["con_voto_docente"] - confrontabili
        riga_confronto = (f"Confronto IA/docente: {riepilogo['confermati']} confermate, "
                          f"{riepilogo['modificati']} modificate")
        if senza > 0:
            riga_confronto += f", {senza} senza voto IA valido"
        righe.append(riga_confronto + ".")

    voci = []
    if riepilogo["con_decisione"]:
        voci.append(f"{riepilogo['con_decisione']} decisioni")
    if riepilogo["con_note"]:
        voci.append(f"{riepilogo['con_note']} note")
    if riepilogo["con_feedback"]:
        voci.append(f"{riepilogo['con_feedback']} feedback")
    if voci:
        righe.append("Compilazione docente: " + ", ".join(voci) + ".")
    controlli = []
    if riepilogo["decisione_senza_voto"]:
        controlli.append(f"{riepilogo['decisione_senza_voto']} con decisione ma senza voto")
    if riepilogo["voto_senza_decisione"]:
        controlli.append(f"{riepilogo['voto_senza_decisione']} con voto ma senza decisione")
    if controlli:
        righe.append("Da completare: " + ", ".join(controlli) + ".")
    return righe


def testo_anteprima_tabella(percorso, massimo_righe=200):
    """Anteprima leggibile della tabella per la GUI, senza aprire Excel."""
    righe = leggi_righe_csv(percorso)
    if not righe:
        return "Nessuna riga nella tabella.\n"
    riepilogo = riepilogo_tabella(righe)
    testate = [
        f"Tabella: {len(righe)} righe, {riepilogo['con_voto_docente']} con voto del docente compilato.",
        *_righe_riepilogo(riepilogo),
        "",
    ]
    campi = (
        ("Errori", "errori"), ("Omissioni", "omissioni"),
        ("Punti di forza", "punti_di_forza"), ("Feedback", "feedback_finale"),
        ("Motivazione voto", "motivazione_voto"),
        ("Decisione", "decisione_docente"), ("Note", "note_docente"),
    )
    for riga in righe[:massimo_righe]:
        codice = (riga.get("codice") or "").strip()
        studente = (riga.get("studente") or "").strip()
        testate.append(f"{codice} - {studente}".strip(" -"))
        proposto = _ripristina_cella(riga.get("voto_proposto_ia"))
        docente = _ripristina_cella(riga.get("voto_docente"))
        voti = []
        if proposto:
            voti.append(f"proposto IA: {proposto}")
        if docente:
            voti.append(f"docente: {docente}")
        if voti:
            testate.append("  Voto: " + " | ".join(voti))
        for etichetta, campo in campi:
            valore = _ripristina_cella(riga.get(campo))
            if valore:
                testate.append(f"  {etichetta}: {valore}")
        testate.append("")
    if len(righe) > massimo_righe:
        testate.append(f"... e altre {len(righe) - massimo_righe} righe: apri il file .xlsx per vederle tutte.")
    return "\n".join(testate).strip() + "\n"


def main():
    parser = argparse.ArgumentParser(
        description="Incrocia la risposta dell'agente IA con la mappa locale e prepara la tabella da confermare.")
    parser.add_argument("risposta", help="file di testo con la risposta dell'agente (tabella CSV)")
    parser.add_argument("--lotto", default="uscita-classe",
                        help="cartella del lotto uscita da lotto.py (default: uscita-classe)")
    parser.add_argument("--uscita", help="file CSV di uscita (default: dentro la cartella del lotto)")
    parser.add_argument("--esporta-feedback", action="store_true",
                        help="crea anche una scheda .txt per studente con il feedback_finale compilato")
    parser.add_argument("--versione", action="version", version=f"%(prog)s {VERSIONE}")
    args = parser.parse_args()

    try:
        risultato = esegui_trascodifica(args.risposta, lotto=args.lotto, uscita=args.uscita)
    except (OSError, RuntimeError, ValueError) as errore:
        print(f"Errore: {errore}", file=sys.stderr)
        return 2

    print(f"Prove in mappa: {len(risultato['mappa'])}; righe lette dalla risposta: {risultato['esiti']}")
    if risultato.get("risposta_troncata"):
        print(f"Attenzione: la risposta supera {MAX_DIMENSIONE_RISPOSTA} byte: letta solo la prima parte.")
    if risultato["sconosciute"]:
        print(f"Attenzione: codici sconosciuti ignorati: {', '.join(risultato['sconosciute'])}")
    if risultato.get("duplicati"):
        print(f"Attenzione: codici ripetuti nella risposta (vale solo l'ultima riga): "
              f"{', '.join(risultato['duplicati'])}")
    if risultato["mancanti"]:
        print(f"Prove senza esito nella risposta (marcate {NESSUNA_RISPOSTA}):")
        for riga in risultato["mancanti"]:
            print(f"- {riga['codice']} ({riga['studente']})")
    print(f"Tabella per il docente: {risultato['uscita']}")
    print(f"Tabella Excel con testo a capo: {risultato['uscita_xlsx']}")
    if risultato.get("conservati"):
        print(f"Valori del docente conservati dal calcolo precedente: {risultato['conservati']} righe.")
    if risultato.get("feedback_conservati"):
        print(f"Feedback personalizzati dal docente conservati: {risultato['feedback_conservati']} righe.")
    if risultato.get("backup"):
        print(f"Copia di sicurezza della tabella precedente: {len(risultato['backup'])} file "
              f"in {Path(risultato['backup'][0]).parent}")
    print("Compila solo voto_docente, decisione_docente e note_docente: la valutazione resta tua.")
    print("Il file contiene i nomi degli studenti: non condividerlo.")
    if risultato.get("avviso_voto"):
        print(f"Attenzione: {risultato['avviso_voto']}")
    if args.esporta_feedback:
        esito_feedback = esporta_feedback(risultato["uscita"])
        print(f"Schede feedback: {esito_feedback['creati']} in {esito_feedback['cartella']} "
              "(testo, HTML e indice.html)")
        if esito_feedback.get("rimossi"):
            print(f"Schede di studenti non piu' in tabella rimosse: {esito_feedback['rimossi']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
