#!/usr/bin/env python3
"""Piccole utilita' condivise dai moduli del prototipo.

- scrittura atomica dei file (niente file troncati se l'app viene chiusa a meta');
- scrittura/lettura CSV con punto e virgola in UTF-8 con BOM (Excel-friendly);
- protezione delle celle CSV da formule Excel (CSV injection): la risposta
  dell'agente IA e' testo esterno e non deve mai diventare una formula.
"""

import contextlib
import csv
import io
import os
import re
import tempfile
import unicodedata
from pathlib import Path

DELIMITATORE_CSV = ";"

# Nomi dei file prodotti dal lotto, condivisi da lotto.py, trascodifica.py e GUI.
FILE_MAPPA = "NON_CONDIVIDERE_mappa_identita.csv"
FILE_MAPPA_CIFRATA = FILE_MAPPA + ".enc"
FILE_RAPPORTO = "NON_CONDIVIDERE_rapporto_revisione.md"
FILE_BUNDLE = "DA_CONDIVIDERE_con_agente.md"
FILE_VALUTAZIONI = "NON_CONDIVIDERE_valutazioni_da_confermare.csv"
FILE_VALUTAZIONI_XLSX = "NON_CONDIVIDERE_valutazioni_da_confermare.xlsx"
FILE_RISPOSTA = "risposta_agente.txt"
FILE_RICHIESTA_VOTO = "richiesta_voto.txt"
FILE_REGISTRO = "NON_CONDIVIDERE_registro_voti.csv"
FILE_REGISTRO_ANONIMO = "NON_CONDIVIDERE_registro_voti_anonimo.csv"
FILE_REGISTRO_XLSX = "NON_CONDIVIDERE_registro_voti.xlsx"
FILE_REGISTRO_ANONIMO_XLSX = "NON_CONDIVIDERE_registro_voti_anonimo.xlsx"
FILE_REGISTRO_HTML = "NON_CONDIVIDERE_registro_voti.html"
FILE_REGISTRO_ANONIMO_HTML = "NON_CONDIVIDERE_registro_voti_anonimo.html"
# Tutti i file prodotti dall'esportazione del registro: da rimuovere in "Svuota lotto".
FILE_REGISTRI = (FILE_REGISTRO, FILE_REGISTRO_ANONIMO, FILE_REGISTRO_XLSX,
                 FILE_REGISTRO_ANONIMO_XLSX, FILE_REGISTRO_HTML, FILE_REGISTRO_ANONIMO_HTML)
CARTELLA_FEEDBACK = "NON_CONDIVIDERE_schede_feedback"
CARTELLA_BACKUP = "backup"
VERSIONE = "0.43.0"
MAX_FILE_CONFIGURAZIONE = 5_000_000  # 5 MB per elenchi e file di testo del docente
MAX_FILE_CSV = 20_000_000  # 20 MB per mappa e tabelle CSV (difesa da file enormi)
MAX_BACKUP = 20  # quanti file conservare in backup/ (i piu' recenti)

# Nomi di file/cartelle non utilizzabili su Windows: prefisso "_" quando servono come nome.
NOMI_RISERVATI_WINDOWS = {
    "CON", "PRN", "AUX", "NUL",
    "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
    "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9",
}

_RE_CODICE = re.compile(r"^[A-Z0-9]{5}$")
_RE_CARATTERI_INVISIBILI = re.compile(
    r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f\u061c\u200b-\u200f\u202a-\u202e\u2060-\u2069\ufeff]")


def codice_valido(codice):
    """True se il codice ha esattamente il formato atteso (difesa da percorsi anomali)."""
    return bool(_RE_CODICE.fullmatch(str(codice or "")))


def senza_accenti(testo):
    """Riporta il testo a lettere base (Niccolò -> Niccolo): confronti tolleranti all'OCR."""
    normalizzato = unicodedata.normalize("NFD", testo or "")
    return "".join(carattere for carattere in normalizzato if unicodedata.category(carattere) != "Mn")


def testo_sicuro_csv(valore):
    """Rende innocuo un valore che Excel potrebbe interpretare come formula.

    Controlla anche dopo eventuali spazi iniziali: alcune versioni di Excel/LibreOffice
    ignorano gli spazi prima di valutare una cella come formula.
    """
    testo = _RE_CARATTERI_INVISIBILI.sub(" ", "" if valore is None else str(valore))
    inizio = testo.lstrip()[:1]
    if testo[:1] in ("\t", "\r") or inizio in ("=", "+", "-", "@"):
        return "'" + testo
    return testo


def scrivi_bytes_sicuro(percorso, dati):
    """Scrittura atomica di dati binari: file temporaneo nella stessa cartella, poi sostituzione."""
    percorso = Path(percorso)
    percorso.parent.mkdir(parents=True, exist_ok=True)
    descrittore, temporaneo = tempfile.mkstemp(
        dir=str(percorso.parent), prefix=".tmp-", suffix=percorso.suffix)
    try:
        with os.fdopen(descrittore, "wb") as file:
            file.write(dati)
            file.flush()
            os.fsync(file.fileno())
        os.replace(temporaneo, percorso)
    except BaseException:
        with contextlib.suppress(OSError):
            os.unlink(temporaneo)
        raise


def scrivi_testo_sicuro(percorso, testo, encoding="utf-8"):
    """Scrittura atomica di testo (nessun file troncato se il programma viene chiuso a meta')."""
    scrivi_bytes_sicuro(percorso, testo.encode(encoding))


def _decodifica_testo(dati, encoding="utf-8-sig"):
    try:
        return dati.decode(encoding)
    except UnicodeDecodeError:
        return dati.decode("cp1252", errors="replace")


def leggi_bytes_limitato(percorso, massimo=MAX_FILE_CSV, etichetta="file"):
    """Legge un file binario con limite in byte, anche se il file cresce durante la lettura."""
    percorso = Path(percorso)
    with percorso.open("rb") as file:
        dati = file.read(massimo + 1)
    if len(dati) > massimo:
        raise RuntimeError(
            f"File {etichetta} troppo grande (oltre {massimo} byte): {percorso}")
    return dati


def leggi_testo_limitato(percorso, massimo=MAX_FILE_CONFIGURAZIONE, etichetta="file"):
    """Legge un file di testo con limite in byte (difesa da file enormi).

    Usa UTF-8 con BOM oppure ripiega su cp1252 (file ANSI). Solleva RuntimeError se supera il limite.
    """
    return _decodifica_testo(leggi_bytes_limitato(percorso, massimo, etichetta))


def leggi_righe_csv(percorso, delimiter=DELIMITATORE_CSV):
    """Righe di un CSV come dizionari; accetta file con o senza BOM e salvati in ANSI."""
    percorso = Path(percorso)
    if not percorso.exists():
        return []
    # Lettura limitata condivisa: non carica in memoria un CSV enorme.
    dati = leggi_bytes_limitato(percorso, MAX_FILE_CSV, "CSV")
    # Il limite predefinito di csv (128 KB per cella) rifiuterebbe una cella molto lunga
    # pur entro il limite del file: alzalo (una sola volta) fino a MAX_FILE_CSV.
    if csv.field_size_limit() < MAX_FILE_CSV:
        csv.field_size_limit(MAX_FILE_CSV)
    try:
        testo = dati.decode("utf-8-sig")
    except UnicodeDecodeError:
        # file modificato a mano e salvato in ANSI (es. Blocco note su Windows)
        testo = dati.decode("cp1252", errors="replace")
    # Righe malformate (colonne in eccesso o mancanti): niente chiave None o valori None
    try:
        lettore = csv.DictReader(io.StringIO(testo, newline=""), delimiter=delimiter)
        return [
            {chiave: (valore if valore is not None else "")
             for chiave, valore in riga.items() if chiave is not None}
            for riga in lettore
        ]
    except csv.Error as errore:
        raise RuntimeError(f"CSV non leggibile ({percorso}): {errore}") from errore


def bundle_chiede_voto(percorso, limite=262_144):
    """True/False se il file per l'IA chiede la proposta di voto; None se il file manca.

    Legge solo l'inizio del file: l'intestazione della tabella sta prima delle prove.
    """
    percorso = Path(percorso)
    if not percorso.is_file():
        return None
    try:
        with percorso.open("rb") as file:
            contenuto = file.read(limite).decode("utf-8-sig", errors="replace")
    except OSError:
        return False
    return "voto_proposto;motivazione_voto" in contenuto


def scrivi_righe_csv(percorso, campi, righe, delimiter=DELIMITATORE_CSV,
                     encoding="utf-8-sig", proteggi=True):
    """Scrive un CSV in modo atomico, neutralizzando le celle pericolose per Excel."""
    contenitore = io.StringIO(newline="")
    scrittore = csv.DictWriter(contenitore, fieldnames=campi, delimiter=delimiter,
                               extrasaction="ignore")
    scrittore.writeheader()
    for riga in righe:
        dati = dict(riga)
        if proteggi:
            dati = {chiave: testo_sicuro_csv(valore) for chiave, valore in dati.items()}
        scrittore.writerow(dati)
    scrivi_testo_sicuro(percorso, contenitore.getvalue(), encoding=encoding)


def pota_backup(cartella, massimo=MAX_BACKUP, prefissi=None, suffisso=None):
    """Mantiene solo i backup piu' recenti della cartella, per non farla crescere all'infinito.

    prefissi limita la rotazione ai file che iniziano con quei nomi (la mappa e le tabelle
    condividono backup/); suffisso la limita per estensione (es. ".bak").
    """
    cartella = Path(cartella)
    if not cartella.is_dir():
        return

    def _data_file(percorso):
        try:
            return percorso.stat().st_mtime
        except OSError:
            return 0.0

    def _e_backup(percorso):
        try:
            if not percorso.is_file():
                return False
        except OSError:
            return False
        if prefissi is not None and not percorso.name.startswith(tuple(prefissi)):
            return False
        return suffisso is None or percorso.name.endswith(suffisso)

    try:
        voci = list(cartella.iterdir())
    except OSError:
        return
    file_backup = sorted((p for p in voci if _e_backup(p)),
                         key=_data_file, reverse=True)
    for vecchio in file_backup[massimo:]:
        with contextlib.suppress(OSError):
            vecchio.unlink()
