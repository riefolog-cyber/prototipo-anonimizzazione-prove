#!/usr/bin/env python3
"""Finestra grafica del prototipo: anonimizza, rivedi, file per l'IA, tabella finale.

Si avvia con il doppio clic su avvia_gui.bat (oppure: python gui_lotto.py).
Tutti i passaggi si fanno con i pulsanti: nessun comando da scrivere.
"""

import contextlib
import csv
import difflib
import json
import os
import platform
import queue
import re
import subprocess
import sys
import threading
import time
import tkinter as tk
import traceback
from html import escape as html_escape
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk

import anonimizza
import estrai_testo
import lotto
import profili
import trascodifica
from comuni import (
    CARTELLA_BACKUP,
    CARTELLA_FEEDBACK,
    FILE_RICHIESTA_VOTO,
    FILE_VALUTAZIONI_XLSX,
    MAX_FILE_CONFIGURAZIONE,
    VERSIONE,
    bundle_chiede_voto,
    leggi_righe_csv,
    leggi_testo_limitato,
    scrivi_testo_sicuro,
    senza_accenti,
)

BASE = Path(__file__).resolve().parent
DEMO = BASE / "demo"
FILE_IMPOSTAZIONI = "impostazioni_gui.json"
CARTELLA_REVISIONE = lotto.CARTELLA_REVISIONE

COLORI = {
    # Tema 0.41.7 "petrolio e ottone": fondo carta calda, superfici bianche, testata
    # petrolio profondo con accento ottone e gradiente ottone -> terracotta -> petrolio.
    "sfondo": "#F2F0E9",
    "superficie": "#FFFFFF",
    "superficie_alt": "#F8F6EF",
    "superficie_testa": "#EDF2EF",
    "bordo": "#DCE1DA",
    "bordo_forte": "#C4CBC2",
    "ombra": "#E4E1D4",
    "testo": "#1B2422",
    "testo_tenue": "#5E675F",
    "primario": "#1F5A63",
    "primario_scuro": "#0D262B",
    "primario_hover": "#174A52",
    "primario_soft": "#E2EFF0",
    "accento": "#C08A2E",
    "accento_chiaro": "#E8CF9C",
    "accento_scuro": "#6B4A0F",
    "accento_soft": "#FAF1DD",
    "testata_testo": "#B7CACB",
    "testata_pillola": "#173A41",
    "testata_bordo": "#3C6168",
    "testata_accento": "#F0D89B",
    "ok": "#0E7C5B",
    "ok_bordo": "#A8DFCC",
    "ok_sfondo": "#E3F4ED",
    "attenzione": "#9A5408",
    "attenzione_bordo": "#F3D3A2",
    "attenzione_sfondo": "#FDF0DC",
    "errore": "#B4233C",
    "errore_bordo": "#F0BCC5",
    "errore_hover": "#FBE0E5",
    "errore_sfondo": "#FCEBEF",
    "esclusa_sfondo": "#ECEAE4",
    "selezione": "#D8E9EA",
    "stepper": "#0A1F23",
    "stepper_testo": "#A2BFBF",
    "stepper_sep": "#4A7276",
    "stepper_fatto": "#8CE0BE",
    "stepper_hover": "#123238",
    "gradiente": ("#C08A2E", "#A85A44", "#1F5A63"),
    "evidenzia": "#F6DFA8",
    "disabilitato_sfondo": "#F1EFE9",
    "disabilitato_bordo": "#E5E0D7",
    "disabilitato_testo": "#A39F93",
    "primario_disabilitato": "#B9CFD1",
    "primario_disabilitato_testo": "#F3F8F8",
    "progressione_fondo": "#124A52",
    "diff_rimosso_sfondo": "#FFF1F2",
    "diff_rimosso_testo": "#9F1239",
    "diff_aggiunto_sfondo": "#ECFDF5",
    "diff_aggiunto_testo": "#065F46",
    "barra_testo": "#E9F1F1",
    "barra_testo_tenue": "#AFC4C4",
    "barra_ok": "#8CE0BE",
}

ESTENSIONI_APRIBILI = {".md", ".txt", ".csv", ".xlsx", ".html", ".pdf"}

FONT_BASE = ("Segoe UI", 10)
FONT_PICCOLO = ("Segoe UI", 9)
FONT_PICCOLO_BOLD = ("Segoe UI Semibold", 9)
FONT_SEZIONE = ("Segoe UI Semibold", 14)
FONT_PULSANTE = ("Segoe UI Semibold", 10)
FONT_TESTO = ("Consolas", 10)
FONT_TITOLO = ("Segoe UI Semibold", 24)
FONT_STEPPER = ("Segoe UI Semibold", 9)
FONT_BADGE = ("Segoe UI Semibold", 12)
FONT_CHIP = ("Segoe UI Semibold", 9)
FONT_ETICHETTA = ("Segoe UI Semibold", 9)

MAX_CORRISPONDENZE_CERCA = 3000
MAX_SOSTITUZIONI_TUTTE = 10_000
MAX_TESTO_DIFF = 20_000_000

COLONNE_ELENCO = (
    ("codice", "Codice", 80),
    ("studente", "Studente", 210),
    ("file", "File di partenza", 210),
    ("stato", "Stato del testo", 240),
    ("voto", "Voto docente", 100),
)

HINT_EXCEL = ("Excel salvato dopo la tabella CSV: premi 'Importa da Excel' per riportare "
              "voti, decisioni, note e feedback.")
TESTO_RISERVATEZZA = "Solo locale · esce solo DA_CONDIVIDERE_con_agente.md"
LARGHEZZA_LAYOUT_COMPATTO = 900  # sotto questa larghezza la finestra usa il layout compatto
ZOOM_INTERFACCIA_DEFAULT = 100
ZOOM_INTERFACCIA_MIN = 80
ZOOM_INTERFACCIA_MAX = 140
PASSO_ZOOM_INTERFACCIA = 10
_SCALING_BASE = None  # valore di tk scaling a 100% (impostato all'avvio dell'app)


def _mano_sui_pulsanti(widget):
    """Cursore a mano su tutti i pulsanti (ttk non lo imposta da solo)."""
    try:
        figli = widget.winfo_children()
    except tk.TclError:
        return
    for figlio in figli:
        if isinstance(figlio, (ttk.Button, tk.Button)):
            with contextlib.suppress(tk.TclError):
                figlio.configure(cursor="hand2")
        _mano_sui_pulsanti(figlio)


def _rendi_cliccabile(widget, comando):
    """Rende un'etichetta-pulsante raggiungibile da tastiera (Tab, Invio, Spazio).

    L'anello di focus usa highlightcolor, visibile solo se il widget ha highlightthickness > 0.
    """
    with contextlib.suppress(tk.TclError):
        widget.configure(takefocus=1)
    widget.bind("<Return>", lambda _evento: comando())
    widget.bind("<space>", lambda _evento: comando())
    return widget


def _fattore_scaling(widget):
    """Fattore di zoom dell'interfaccia (1.0 = 100%), da tk scaling rispetto all'avvio."""
    try:
        scala = float(widget.tk.call("tk", "scaling"))
    except (tk.TclError, ValueError, TypeError):
        return 1.0
    base = _SCALING_BASE or scala
    return max(0.5, min(3.0, scala / base)) if base else 1.0


def _px_zoom(widget, valore):
    """Misura in pixel adattata allo zoom dell'interfaccia (colonne, altezze)."""
    return int(round(valore * _fattore_scaling(widget)))


def _abilita_dpi():
    """Nitidezza su Windows: rende la finestra non sfocata ai DPI alti."""
    if os.name == "nt":
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except (AttributeError, OSError):
            pass


def _valore_iniziale(preferito, alternativo):
    return str(preferito) if preferito.exists() else str(alternativo)


def _esiste(percorso):
    """True se il percorso esiste; un percorso salvato non valido non blocca l'avvio."""
    try:
        return Path(percorso).exists()
    except (OSError, ValueError):
        return False


def _cartella_dentro(percorso, cartella):
    """True se percorso e' uguale a cartella o si trova al suo interno."""
    try:
        percorso_risolto = Path(percorso).resolve()
        cartella_risolta = Path(cartella).resolve()
    except (OSError, RuntimeError, ValueError):
        return False
    return percorso_risolto == cartella_risolta or cartella_risolta in percorso_risolto.parents


def _hex_rgb(colore):
    colore = colore.lstrip("#")
    return tuple(int(colore[i:i + 2], 16) for i in (0, 2, 4))


def _rgb_hex(rgb):
    return "#{:02X}{:02X}{:02X}".format(*(max(0, min(255, int(valore))) for valore in rgb))


def _gradiente(colori, frazione):
    """Colore interpolato lungo una scala di colori (0.0 -> primo, 1.0 -> ultimo)."""
    if frazione <= 0:
        return colori[0]
    if frazione >= 1:
        return colori[-1]
    posizione = frazione * (len(colori) - 1)
    indice = min(int(posizione), len(colori) - 2)
    quota = posizione - indice
    inizio, fine = _hex_rgb(colori[indice]), _hex_rgb(colori[indice + 1])
    return _rgb_hex(a + (b - a) * quota for a, b in zip(inizio, fine, strict=True))


def _disegna_gradiente(canvas, colori=None, passi=56):
    """Disegna una sottile striscia multicolore sul canvas (usata come accento grafico).

    La firma di dimensioni/colori evita di ricreare i rettangoli a ogni <Configure>
    quando la dimensione non e' cambiata davvero.
    """
    colori = tuple(colori or COLORI["gradiente"])
    larghezza = max(1, canvas.winfo_width())
    altezza = max(1, canvas.winfo_height())
    firma = (larghezza, altezza, colori, passi)
    if getattr(canvas, "_gradiente_firma", None) == firma:
        return
    canvas._gradiente_firma = firma
    canvas.delete("gradiente")
    for indice in range(passi):
        x1 = int(larghezza * indice / passi)
        x2 = int(larghezza * (indice + 1) / passi) + 1
        canvas.create_rectangle(x1, 0, x2, altezza,
                                fill=_gradiente(colori, indice / max(1, passi - 1)),
                                outline="", tags="gradiente")


def _testata_finestra(finestra, titolo, sottotitolo, etichetta=None, colore_etichetta=None):
    """Testata coordinata per editor, anteprime e diff: marchio, titolo e striscia gradiente."""
    testata = tk.Frame(finestra, bg=COLORI["primario_scuro"])
    testata.pack(fill="x")
    interno = tk.Frame(testata, bg=COLORI["primario_scuro"])
    interno.pack(fill="x", padx=24, pady=(15, 14))
    marchio = tk.Canvas(interno, width=40, height=40, bg=COLORI["primario_scuro"],
                        highlightthickness=0, bd=0)
    marchio.pack(side="left", padx=(0, 13))
    marchio.create_polygon(9, 2, 31, 2, 38, 9, 38, 31, 31, 38, 9, 38, 2, 31, 2, 9,
                           fill=COLORI["accento"], outline=COLORI["testata_accento"],
                           width=1, smooth=True, splinesteps=12)
    marchio.create_text(20, 20, text="PA", fill=COLORI["primario_scuro"], font=FONT_BADGE)
    testo = tk.Frame(interno, bg=COLORI["primario_scuro"])
    testo.pack(side="left", fill="x", expand=True)
    riga = tk.Frame(testo, bg=COLORI["primario_scuro"])
    riga.pack(fill="x")
    tk.Label(riga, text=titolo, bg=COLORI["primario_scuro"], fg="#FFFFFF",
             font=FONT_SEZIONE, anchor="w").pack(side="left")
    if etichetta:
        tk.Label(riga, text=etichetta, bg=colore_etichetta or COLORI["primario"],
                 fg="#FFFFFF", font=FONT_CHIP, padx=10, pady=3,
                 highlightthickness=1,
                 highlightbackground=COLORI["testata_testo"]).pack(side="right", padx=(10, 0))
    tk.Label(testo, text=sottotitolo, bg=COLORI["primario_scuro"],
             fg=COLORI["testata_testo"], font=FONT_PICCOLO, anchor="w").pack(
        anchor="w", pady=(2, 0))
    striscia = tk.Canvas(testata, height=4, bg=COLORI["accento"], highlightthickness=0, bd=0)
    striscia.pack(fill="x")
    striscia.bind("<Configure>", lambda _evento, c=striscia: _disegna_gradiente(c))
    return testata


class _FinestraTesto(tk.Toplevel):
    """Base comune per editor e anteprima: testata, ricerca, conteggio parole."""

    def __init__(self, genitore, titolo, sottotitolo, contenuto="", modificabile=False,
                 larghezza=940, altezza=680):
        super().__init__(genitore)
        self.title(titolo)
        self.minsize(640, 420)
        self.configure(bg=COLORI["sfondo"])
        self.transient(genitore)

        _testata_finestra(
            self, titolo, sottotitolo,
            etichetta="Modifica" if modificabile else "Sola lettura",
            colore_etichetta=COLORI["primario"] if modificabile else COLORI["testo_tenue"])

        esterno = ttk.Frame(self, padding=(20, 16, 20, 16))
        esterno.pack(fill="both", expand=True)

        strumenti = ttk.Frame(esterno, style="Strumenti.TFrame", padding=(16, 11))
        strumenti.pack(fill="x", pady=(0, 12))
        riga_cerca = ttk.Frame(strumenti, style="Strumenti.TFrame")
        riga_cerca.pack(fill="x")
        ttk.Label(riga_cerca, text="Cerca nel testo", style="EtichettaStrumenti.TLabel").pack(
            side="left", padx=(0, 8))
        self.var_cerca = tk.StringVar()
        self.ent_cerca = ttk.Entry(riga_cerca, textvariable=self.var_cerca, width=32)
        self.ent_cerca.pack(side="left")
        self.ent_cerca.bind("<Return>", lambda _evento: self._cerca(True))
        self.ent_cerca.bind("<Shift-Return>", lambda _evento: self._cerca(False))
        self.ent_cerca.bind("<Escape>", lambda _evento: self._pulisci_cerca())
        ttk.Label(riga_cerca, text="Invio: successiva · Maiusc+Invio: precedente · Esc: pulisci",
                  style="TenueStrumenti.TLabel").pack(side="left", padx=(12, 0))
        self.lbl_cerca = ttk.Label(riga_cerca, text="", style="Cerca.TLabel")
        self.lbl_cerca.pack(side="right")
        self.var_capo = tk.BooleanVar(value=True)
        ttk.Checkbutton(riga_cerca, text="Capo automatico", variable=self.var_capo,
                        style="Strumenti.TCheckbutton",
                        command=self._aggiorna_capo).pack(side="right", padx=(0, 12))
        if modificabile:
            riga_sostituisci = ttk.Frame(strumenti, style="Strumenti.TFrame")
            riga_sostituisci.pack(fill="x", pady=(8, 0))
            ttk.Label(riga_sostituisci, text="Sostituisci con",
                      style="EtichettaStrumenti.TLabel").pack(side="left", padx=(0, 8))
            self.var_sostituisci = tk.StringVar()
            self.ent_sostituisci = ttk.Entry(riga_sostituisci, textvariable=self.var_sostituisci,
                                            width=32)
            self.ent_sostituisci.pack(side="left")
            self.ent_sostituisci.bind("<Return>", lambda _evento: self._sostituisci())
            ttk.Button(riga_sostituisci, text="Sostituisci", style="Strumento.TButton",
                       command=self._sostituisci).pack(side="left", padx=(10, 0))
            ttk.Button(riga_sostituisci, text="Sostituisci tutti", style="Strumento.TButton",
                       command=lambda: self._sostituisci(tutto=True)).pack(side="left", padx=(6, 0))

        # La barra in basso viene impacchettata prima dell'area testo: resta sempre
        # visibile (pulsanti Salva/Chiudi e conteggio) anche se la finestra e' bassa.
        self.barra = ttk.Frame(esterno, style="Strumenti.TFrame", padding=(16, 11))
        self.barra.pack(side="bottom", fill="x", pady=(12, 0))
        tk.Frame(esterno, bg=COLORI["bordo"], height=1).pack(side="bottom", fill="x")
        self.etichetta_stato = ttk.Label(self.barra, text="", style="TenueStrumenti.TLabel")
        self.etichetta_stato.pack(side="left")
        self.lbl_conteggio = ttk.Label(self.barra, text="", style="Cerca.TLabel")
        self.lbl_conteggio.pack(side="left", padx=(14, 0))
        self.lbl_posizione = ttk.Label(self.barra, text="", style="TenueStrumenti.TLabel")
        self.lbl_posizione.pack(side="left", padx=(14, 0))

        contenitore = ttk.Frame(esterno, style="Card.TFrame")
        contenitore.pack(fill="both", expand=True)
        contenitore.columnconfigure(1, weight=1)
        contenitore.rowconfigure(0, weight=1)
        # Margine con i numeri di riga: mostrato solo senza capo automatico,
        # cosi' una riga logica coincide sempre con una riga visuale.
        self.numeri_riga = tk.Text(
            contenitore, width=4, padx=6, pady=14, takefocus=0, bd=0,
            background=COLORI["superficie_alt"], foreground=COLORI["testo_tenue"],
            font=FONT_TESTO, state="disabled", wrap="none", spacing2=2,
            highlightthickness=0, cursor="arrow")
        self.numeri_riga.grid(row=0, column=0, sticky="ns")
        self.numeri_riga.grid_remove()
        self.testo = tk.Text(
            contenitore, wrap="word", font=FONT_TESTO, relief="flat", undo=modificabile,
            height=14, bg="#FFFFFF", fg=COLORI["testo"], padx=16, pady=14, spacing2=2,
            insertbackground=COLORI["primario"], insertwidth=2,
            selectbackground=COLORI["selezione"], selectforeground=COLORI["testo"],
            highlightthickness=1, highlightbackground=COLORI["bordo"],
            highlightcolor=COLORI["primario"])
        scorri = ttk.Scrollbar(contenitore, command=self.testo.yview)
        self.scorri_orizzontale = ttk.Scrollbar(contenitore, orient="horizontal",
                                               command=self.testo.xview)

        def aggiorna_scorrimento(primo, ultimo):
            scorri.set(primo, ultimo)
            if self.numeri_riga.winfo_manager():
                self.numeri_riga.yview_moveto(primo)

        self.testo.configure(yscrollcommand=aggiorna_scorrimento,
                             xscrollcommand=self.scorri_orizzontale.set)
        self.testo.grid(row=0, column=1, sticky="nsew")
        scorri.grid(row=0, column=2, sticky="ns")
        self.scorri_orizzontale.grid(row=1, column=1, sticky="ew")
        # Visibile solo senza capo automatico (testo su una riga).
        self.scorri_orizzontale.grid_remove()
        self.testo.tag_configure("riga_corrente", background=COLORI["superficie_alt"])
        self.testo.tag_configure("trova", background=COLORI["evidenzia"])
        self.testo.tag_configure("corrente", background=COLORI["accento"],
                                 foreground=COLORI["primario_scuro"])
        self.testo.insert("1.0", contenuto)
        self.testo.edit_modified(False)
        self.testo.edit_reset()
        self._dimensione_font = FONT_TESTO[1]
        self.bind("<Control-plus>", lambda _evento: self._cambia_zoom(1))
        self.bind("<Control-equal>", lambda _evento: self._cambia_zoom(1))
        self.bind("<Control-minus>", lambda _evento: self._cambia_zoom(-1))
        self.bind("<Control-0>", lambda _evento: self._cambia_zoom(0, assoluto=True))
        self.testo.bind("<Control-MouseWheel>", self._zoom_rotella)
        self._ultimo_conteggio = 0.0
        self._timer_conteggio = None
        self._timer_cerca = None
        self.bind("<Destroy>", self._annulla_timer_conteggio, add="+")
        self.bind("<Destroy>", self._annulla_timer_cerca, add="+")

        self.var_cerca.trace_add("write", lambda *_argomenti: self._pianifica_cerca())
        self.bind("<Control-f>", self._vai_cerca)
        self.bind("<Escape>", lambda _evento: self.destroy())
        self.testo.bind("<KeyRelease>", self._aggiorna_posizione, add="+")
        self.testo.bind("<ButtonRelease-1>", self._aggiorna_posizione, add="+")
        self.testo.bind("<FocusOut>", lambda _evento: self._aggiorna_conteggio(), add="+")
        self._aggiorna_conteggio()
        self._aggiorna_posizione()
        self.update_idletasks()
        x = genitore.winfo_rootx() + max(0, (genitore.winfo_width() - larghezza) // 2)
        y = genitore.winfo_rooty() + max(0, (genitore.winfo_height() - altezza) // 2)
        self.geometry(f"{larghezza}x{altezza}+{max(0, x)}+{max(0, y)}")
        self.after_idle(lambda: _mano_sui_pulsanti(self))
        self.testo.focus_set()

    def _cambia_zoom(self, passo, assoluto=False):
        """Zoom del testo: Ctrl+piu'/Ctrl+meno, Ctrl+rotella; Ctrl+0 ripristina."""
        dimensione = FONT_TESTO[1] if assoluto else self._dimensione_font + passo
        self._dimensione_font = max(7, min(28, dimensione))
        self.testo.configure(font=(FONT_TESTO[0], self._dimensione_font))
        self.numeri_riga.configure(font=(FONT_TESTO[0], self._dimensione_font))
        self._aggiorna_numeri()

    def _zoom_rotella(self, evento):
        if getattr(evento, "delta", 0):
            self._cambia_zoom(1 if evento.delta > 0 else -1)
        return "break"

    def _aggiorna_capo(self):
        """Capo automatico on/off: senza wrap compaiono barra orizzontale e numeri di riga."""
        if self.var_capo.get():
            self.testo.configure(wrap="word")
            self.scorri_orizzontale.grid_remove()
            self.numeri_riga.grid_remove()
        else:
            self.testo.configure(wrap="none")
            self.scorri_orizzontale.grid()
            self.numeri_riga.grid()
            self._aggiorna_numeri()

    def _aggiorna_numeri(self):
        """Riscrive il margine con i numeri di riga (solo quando e' visibile)."""
        if not self.numeri_riga.winfo_manager():
            return
        righe = max(1, int(self.testo.index("end-1c").split(".")[0]))
        self.numeri_riga.configure(width=max(3, len(str(righe)) + 1), state="normal")
        self.numeri_riga.delete("1.0", "end")
        self.numeri_riga.insert("1.0", "\n".join(str(numero) for numero in range(1, righe + 1)))
        self.numeri_riga.configure(state="disabled")
        self.numeri_riga.yview_moveto(self.testo.yview()[0])

    def _aggiorna_conteggio(self):
        testo = self.testo.get("1.0", "end-1c")
        self.lbl_conteggio.configure(text=f"{len(testo.split())} parole · {len(testo)} caratteri")
        self._aggiorna_numeri()

    def _annulla_timer_conteggio(self, _evento=None):
        timer = getattr(self, "_timer_conteggio", None)
        if timer is not None:
            with contextlib.suppress(tk.TclError):
                self.after_cancel(timer)
            self._timer_conteggio = None

    def _pianifica_conteggio(self):
        """Aggiorna il conteggio al massimo ogni mezzo secondo: la digitazione resta fluida."""
        try:
            if not self.winfo_exists():
                return
        except tk.TclError:
            return
        adesso = time.monotonic()
        if adesso - self._ultimo_conteggio >= 0.5:
            self._aggiorna_conteggio()
            self._ultimo_conteggio = adesso
        else:
            # Garantisce l'aggiornamento finale anche se si smette di scrivere prima
            # del mezzo secondo: evita conteggi fermi su un valore vecchio.
            if getattr(self, "_timer_conteggio", None) is None:
                try:
                    self._timer_conteggio = self.after(
                        500, self._flush_conteggio)
                except tk.TclError:
                    self._timer_conteggio = None

    def _flush_conteggio(self):
        self._timer_conteggio = None
        try:
            if not self.winfo_exists():
                return
        except tk.TclError:
            return
        try:
            self._aggiorna_conteggio()
        except tk.TclError:
            return
        self._ultimo_conteggio = time.monotonic()

    def _aggiorna_posizione(self, _evento=None):
        riga, colonna = self.testo.index("insert").split(".")
        self.lbl_posizione.configure(text=f"Riga {riga}, colonna {int(colonna) + 1}")
        self.testo.tag_remove("riga_corrente", "1.0", "end")
        self.testo.tag_add("riga_corrente", f"{riga}.0", f"{riga}.end+1c")

    def _vai_cerca(self, _evento=None):
        self.ent_cerca.focus_set()
        self.ent_cerca.select_range(0, "end")
        self.ent_cerca.icursor("end")
        return "break"

    def _pulisci_cerca(self):
        self.var_cerca.set("")
        self.testo.tag_remove("trova", "1.0", "end")
        self.testo.tag_remove("corrente", "1.0", "end")
        self.lbl_cerca.configure(text="")
        self.testo.focus_set()
        return "break"

    def _annulla_timer_cerca(self, _evento=None):
        timer = getattr(self, "_timer_cerca", None)
        if timer is not None:
            with contextlib.suppress(tk.TclError):
                self.after_cancel(timer)
            self._timer_cerca = None

    def _pianifica_cerca(self):
        """Rilancia la ricerca dopo 150 ms: digitando non si ri-scansiona a ogni tasto."""
        self._annulla_timer_cerca()
        try:
            self._timer_cerca = self.after(150, self._cerca_programmata)
        except tk.TclError:
            self._timer_cerca = None

    def _cerca_programmata(self):
        # Se invocata a mano mentre un timer e' ancora pendente, annullalo:
        # altrimenti scarterebbe dopo la chiusura della finestra (errore Tcl).
        with contextlib.suppress(tk.TclError):
            if self._timer_cerca is not None:
                self.after_cancel(self._timer_cerca)
        self._timer_cerca = None
        self._cerca(da_inizio=True)

    def _cerca(self, avanti=True, da_inizio=False):
        """Evidenzia le occorrenze (fino a un limite) e salta alla successiva (o precedente)."""
        termine = self.var_cerca.get()
        self.testo.tag_remove("trova", "1.0", "end")
        self.testo.tag_remove("corrente", "1.0", "end")
        if not termine:
            self.lbl_cerca.configure(text="")
            return "break"
        posizioni = []
        troncato = False
        inizio = "1.0"
        while len(posizioni) < MAX_CORRISPONDENZE_CERCA:
            trovato = self.testo.search(termine, inizio, stopindex="end", nocase=True)
            if not trovato:
                break
            fine = f"{trovato}+{len(termine)}c"
            posizioni.append((trovato, fine))
            self.testo.tag_add("trova", trovato, fine)
            inizio = fine
        if len(posizioni) == MAX_CORRISPONDENZE_CERCA:
            troncato = bool(self.testo.search(termine, inizio, stopindex="end", nocase=True))
        if not posizioni:
            self.lbl_cerca.configure(text="Nessuna corrispondenza")
            return "break"
        cursore = self.testo.index("insert")
        if da_inizio:
            indice = 0
        elif avanti:
            indice = next((i for i, (_a, f) in enumerate(posizioni)
                           if self.testo.compare(f, ">", cursore)), 0)
        else:
            indice = next((i for i in range(len(posizioni) - 1, -1, -1)
                           if self.testo.compare(posizioni[i][1], "<", cursore)), len(posizioni) - 1)
        a, f = posizioni[indice]
        self.testo.tag_add("corrente", a, f)
        self.testo.mark_set("insert", f)
        self.testo.see(a)
        if troncato:
            self.lbl_cerca.configure(
                text=f"{indice + 1} di {len(posizioni)}+ (fermo alle prime {len(posizioni)})")
        else:
            self.lbl_cerca.configure(text=f"{indice + 1} di {len(posizioni)}")
        return "break"

    def _sostituisci(self, tutto=False):
        """Sostituisce l'occorrenza corrente o tutte (come la ricerca: senza badare a maiuscole)."""
        if not hasattr(self, "var_sostituisci"):
            return "break"
        termine = self.var_cerca.get()
        if not termine:
            return "break"
        nuovo = self.var_sostituisci.get()
        # Ogni sostituzione e' un'unita' di undo separata (Tk fonde altrimenti le adiacenti).
        with contextlib.suppress(tk.TclError):
            self.testo.edit_separator()
        if tutto:
            quante = 0

            def _rimpiazza(_corrispondenza):
                nonlocal quante
                quante += 1
                return nuovo

            testo = self.testo.get("1.0", "end-1c")
            nuovo_testo = re.sub(re.escape(termine), _rimpiazza, testo,
                                 count=MAX_SOSTITUZIONI_TUTTE, flags=re.IGNORECASE)
            if quante:
                self._sostituisci_intervallo("1.0", "end-1c", nuovo_testo)
            self.etichetta_stato.configure(
                text=(f"Sostituite {quante} occorrenze." if quante
                      else "Nessuna occorrenza da sostituire."))
        else:
            intervalli = self.testo.tag_ranges("corrente")
            if not intervalli:
                self._cerca(avanti=True, da_inizio=True)
                intervalli = self.testo.tag_ranges("corrente")
            if intervalli:
                self._sostituisci_intervallo(intervalli[0], intervalli[1], nuovo)
                self.etichetta_stato.configure(text="Occorrenza sostituita.")
                self._cerca(avanti=True)
            else:
                self.etichetta_stato.configure(text="Nessuna occorrenza da sostituire.")
        self._aggiorna_conteggio()
        self._aggiorna_posizione()
        return "break"

    def _sostituisci_intervallo(self, inizio, fine, nuovo):
        """Sostituisce un intervallo come UNICA modifica annullabile (undo in un passo)."""
        try:
            # 'replace' del widget Text: delete + insert in un solo passo di undo.
            self.testo.tk.call(self.testo._w, "replace", inizio, fine, nuovo)
        except tk.TclError:
            self.testo.delete(inizio, fine)
            self.testo.insert(inizio, nuovo)


class EditorTesto(_FinestraTesto):
    """Finestra di modifica per un file di testo (revisione, consegna, griglia)."""

    def __init__(self, genitore, percorso, titolo=None, al_salvataggio=None):
        percorso = Path(percorso)
        titolo_base = titolo or f"Modifica - {percorso.name}"
        contenuto = ""
        errore_lettura = None
        autosave = Path(str(percorso) + ".autosave")
        ripristina_autosave = False
        try:
            da_recuperare = autosave.exists() and (
                not percorso.exists() or autosave.stat().st_mtime > percorso.stat().st_mtime)
        except OSError:
            da_recuperare = False
        if da_recuperare:
            try:
                contenuto_salvato = leggi_testo_limitato(autosave, estrai_testo.MAX_TESTO_FILE, "autosave")
                if messagebox.askyesno(
                        "Recupero automatico",
                        f"Esiste una copia di sicurezza piu' recente per {percorso.name}.\nRipristinarla?",
                        parent=genitore):
                    contenuto = contenuto_salvato
                    ripristina_autosave = True
            except (OSError, RuntimeError):
                pass
        if not ripristina_autosave and percorso.exists():
            try:
                contenuto = leggi_testo_limitato(percorso, estrai_testo.MAX_TESTO_FILE,
                                                 "testo da modificare")
            except (OSError, RuntimeError) as errore:
                errore_lettura = errore
        super().__init__(genitore, titolo=percorso.name, sottotitolo=str(percorso),
                         contenuto=contenuto, modificabile=True)
        self.percorso = percorso
        self.al_salvataggio = al_salvataggio
        self.titolo_base = titolo_base
        self.errore_lettura = errore_lettura
        self._contenuto_iniziale = contenuto
        self._testo_su_disco = contenuto
        self.title(self.titolo_base)
        if errore_lettura is not None:
            self.etichetta_stato.configure(text=f"Lettura non riuscita: {errore_lettura}")
        self.testo.edit_modified(False)
        self.testo.bind("<<Modified>>", self._testo_modificato)
        self._timer_autosave = None
        self._pianifica_autosave()
        self.bind("<Destroy>", self._annulla_timer_autosave, add="+")

        ttk.Button(self.barra, text="Chiudi", style="Secondario.TButton",
                   command=self._chiudi).pack(side="right")
        ttk.Button(self.barra, text="Salva (Ctrl+S)", style="Primario.TButton",
                   command=self.salva).pack(side="right", padx=(0, 6))
        self.bind("<Control-s>", lambda _evento: self.salva())
        self.bind("<Control-z>", self._annulla)
        self.bind("<Control-y>", self._ripeti)
        self.bind("<Escape>", lambda _evento: self._chiudi())
        self.protocol("WM_DELETE_WINDOW", self._chiudi)
        self.testo.focus_set()

    def _testo_modificato(self, _evento=None):
        if self.testo.edit_modified():
            self.title("*" + self.titolo_base)
            self.testo.edit_modified(False)
            self.etichetta_stato.configure(text="Modifiche non salvate.")
            self._pianifica_conteggio()

    def _modificato(self):
        return self.testo.get("1.0", "end-1c") != self._contenuto_iniziale

    def _annulla_timer_autosave(self, _evento=None):
        timer = getattr(self, "_timer_autosave", None)
        if timer is not None:
            with contextlib.suppress(tk.TclError):
                self.after_cancel(timer)
            self._timer_autosave = None

    def _pianifica_autosave(self):
        """Salva una copia di sicurezza ogni 2 minuti se ci sono modifiche non salvate."""
        self._annulla_timer_autosave()
        try:
            self._timer_autosave = self.after(120000, self._autosave)
        except tk.TclError:
            self._timer_autosave = None

    def _autosave(self):
        self._timer_autosave = None
        try:
            if not self.winfo_exists():
                return
        except tk.TclError:
            return
        if not self._modificato():
            self._pianifica_autosave()
            return
        try:
            autosave = Path(str(self.percorso) + ".autosave")
            scrivi_testo_sicuro(autosave, self.testo.get("1.0", "end-1c"))
        except OSError:
            pass
        self._pianifica_autosave()

    def _chiudi(self):
        self._annulla_timer_conteggio()
        self._annulla_timer_autosave()
        if self._modificato() and not messagebox.askyesno(
                "Modifiche non salvate", "Chiudere senza salvare le modifiche?", parent=self):
            return
        self.destroy()

    def _annulla(self, _evento=None):
        with contextlib.suppress(tk.TclError):
            self.testo.edit_undo()
        self._aggiorna_conteggio()
        self._aggiorna_posizione()
        return "break"

    def _ripeti(self, _evento=None):
        with contextlib.suppress(tk.TclError):
            self.testo.edit_redo()
        self._aggiorna_conteggio()
        self._aggiorna_posizione()
        return "break"

    def _cambiato_su_disco(self):
        """True se il file e' stato modificato da un altro programma dopo l'apertura."""
        try:
            attuale = leggi_testo_limitato(self.percorso, estrai_testo.MAX_TESTO_FILE,
                                           "testo da modificare")
        except RuntimeError:
            return True  # file diventato troppo grande: chiedi conferma prima di sovrascrivere
        except OSError:
            return True  # stato del file non verificabile: chiedi conferma prima di sovrascrivere
        return attuale != self._testo_su_disco

    def salva(self):
        if self.errore_lettura is not None:
            messagebox.showerror(
                "Salvataggio non possibile",
                f"Il file {self.percorso.name} non e' stato letto all'apertura: "
                "per sicurezza non viene sovrascritto.", parent=self)
            return
        contenuto = self.testo.get("1.0", "end-1c")
        da_scrivere = contenuto if contenuto.endswith("\n") else contenuto + "\n"
        if self._cambiato_su_disco() and not messagebox.askyesno(
                "File modificato su disco",
                f"Il file {self.percorso.name} e' cambiato dopo l'apertura.\n"
                "Sovrascrivere comunque con il testo di questa finestra?",
                parent=self, default=messagebox.NO):
            self.etichetta_stato.configure(
                text="Salvataggio annullato: il file e' cambiato su disco.")
            return
        try:
            scrivi_testo_sicuro(self.percorso, da_scrivere)
            try:
                autosave = Path(str(self.percorso) + ".autosave")
                if autosave.exists():
                    autosave.unlink()
            except OSError:
                pass
        except OSError as errore:
            messagebox.showerror("Salvataggio non riuscito", str(errore), parent=self)
            return
        self._contenuto_iniziale = contenuto
        self._testo_su_disco = da_scrivere
        self.testo.edit_modified(False)
        self.title(self.titolo_base)
        self.etichetta_stato.configure(text="Salvato.")
        if self.al_salvataggio:
            self.al_salvataggio()


class AnteprimaTesto(_FinestraTesto):
    """Finestra di sola lettura per controllare un file o un testo (file per l'IA, diagnostica)."""

    def __init__(self, genitore, percorso=None, titolo="Anteprima", contenuto=None, nome=None):
        percorso_obj = Path(percorso) if percorso is not None else None
        nome_mostrato = nome or (percorso_obj.name if percorso_obj else titolo)
        if contenuto is not None:
            testo_mostrato = contenuto
        elif percorso_obj is not None:
            try:
                testo_mostrato = leggi_testo_limitato(percorso_obj, estrai_testo.MAX_TESTO_FILE,
                                                      "anteprima")
            except (OSError, RuntimeError) as errore:
                testo_mostrato = f"(lettura non riuscita: {errore})"
        else:
            testo_mostrato = ""
        sottotitolo = str(percorso_obj) if percorso_obj is not None else "Sola lettura"
        super().__init__(genitore, titolo=nome_mostrato, sottotitolo=sottotitolo,
                         contenuto=testo_mostrato, modificabile=False)
        self.percorso = percorso_obj
        self.testo.configure(state="disabled")
        ttk.Button(self.barra, text="Chiudi", style="Primario.TButton",
                   command=self.destroy).pack(side="right")
        ttk.Button(self.barra, text="Copia testo", style="Secondario.TButton",
                   command=self._copia).pack(side="right", padx=(0, 6))
        if percorso_obj is not None:
            ttk.Button(self.barra, text="Ricarica", style="Secondario.TButton",
                       command=self._ricarica).pack(side="right", padx=(0, 6))

    def _copia(self):
        self.clipboard_clear()
        self.clipboard_append(self.testo.get("1.0", "end-1c"))
        self.update_idletasks()
        self.etichetta_stato.configure(text="Copiato negli appunti.")

    def _ricarica(self):
        """Rilegge il file dal disco (utile dopo aver rigenerato file per l'IA o tabella)."""
        if self.percorso is None:
            return
        try:
            testo = leggi_testo_limitato(self.percorso, estrai_testo.MAX_TESTO_FILE, "anteprima")
        except (OSError, RuntimeError) as errore:
            self.etichetta_stato.configure(text=f"Lettura non riuscita: {errore}")
            return
        self.testo.configure(state="normal")
        self.testo.delete("1.0", "end")
        self.testo.insert("1.0", testo)
        self.testo.edit_modified(False)
        self.testo.configure(state="disabled")
        self._aggiorna_conteggio()
        self._aggiorna_posizione()
        if self.var_cerca.get():
            self._cerca(da_inizio=True)
        self.etichetta_stato.configure(text="Contenuto ricaricato dal file.")


class FinestraDiff(tk.Toplevel):
    """Confronto affiancato originale/anonimizzato con evidenziazione delle righe cambiate."""

    def __init__(self, genitore, testo_originale, testo_anonimizzato,
                 titolo="Diff: originale vs anonimizzato", etichette=None,
                 sottotitolo="Confronto locale tra trascrizione originale e testo anonimizzato"):
        super().__init__(genitore)
        self.title(titolo)
        self.minsize(820, 500)
        self.configure(bg=COLORI["sfondo"])
        self.transient(genitore)

        righe_orig = testo_originale.splitlines()
        righe_anon = testo_anonimizzato.splitlines()
        operazioni = difflib.SequenceMatcher(None, righe_orig, righe_anon,
                                             autojunk=False).get_opcodes()
        modificate = sum(1 for tag, _i1, _i2, _j1, _j2 in operazioni if tag != "equal")

        _testata_finestra(
            self, "Diff del testo",
            sottotitolo,
            etichetta="Solo locale", colore_etichetta=COLORI["testo_tenue"])

        esterno = ttk.Frame(self, padding=(20, 16, 20, 16))
        esterno.pack(fill="both", expand=True)
        esterno.columnconfigure(0, weight=1)
        esterno.rowconfigure(1, weight=1)

        riepilogo = ttk.Frame(esterno, style="Strumenti.TFrame", padding=(14, 10))
        riepilogo.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        etichetta_sinistra, etichetta_destra = etichette or (
            "Testo originale (non condividere)", "Testo anonimizzato")
        ttk.Label(
            riepilogo,
            text=(f"{len(righe_orig)} righe originali · {len(righe_anon)} righe anonimizzate · "
                  f"{modificate} blocchi modificati"),
            style="EtichettaStrumenti.TLabel").pack(side="left")
        legenda = tk.Frame(riepilogo, bg=COLORI["superficie_alt"])
        legenda.pack(side="right")
        tk.Label(legenda, text=" rimosso/modificato ", bg=COLORI["diff_rimosso_sfondo"],
                 fg=COLORI["diff_rimosso_testo"],
                 font=FONT_PICCOLO_BOLD, padx=4, pady=2).pack(side="left", padx=(0, 6))
        tk.Label(legenda, text=f" {etichetta_destra} ", bg=COLORI["diff_aggiunto_sfondo"],
                 fg=COLORI["diff_aggiunto_testo"],
                 font=FONT_PICCOLO_BOLD, padx=4, pady=2).pack(side="left")

        pannello = ttk.Frame(esterno, style="Card.TFrame")
        pannello.grid(row=1, column=0, sticky="nsew")
        pannello.columnconfigure(0, weight=1, uniform="diff")
        pannello.columnconfigure(1, weight=1, uniform="diff")
        pannello.rowconfigure(1, weight=1)
        for colonna, etichetta, colore in (
            (0, etichetta_sinistra, COLORI["errore"]),
            (1, etichetta_destra, COLORI["ok"]),
        ):
            testa = tk.Frame(pannello, bg=COLORI["superficie_testa"])
            testa.grid(row=0, column=colonna, sticky="ew",
                       padx=(12 if colonna == 0 else 6, 12 if colonna == 1 else 6),
                       pady=(12, 8))
            tk.Label(testa, text=etichetta, bg=COLORI["superficie_testa"], fg=colore,
                     font=FONT_PICCOLO_BOLD, padx=8, pady=4).pack(side="left")

        self.testo_originale = self._pannello_testo(pannello, 0)
        self.testo_anonimizzato = self._pannello_testo(pannello, 1)
        self._popola(self.testo_originale, righe_orig, operazioni, originale=True)
        self._popola(self.testo_anonimizzato, righe_anon, operazioni, originale=False)

        barra = ttk.Frame(esterno, style="Strumenti.TFrame", padding=(14, 10))
        barra.grid(row=2, column=0, sticky="ew", pady=(12, 0))
        ttk.Label(barra, text="Le modifiche restano solo su questo computer.",
                  style="TenueStrumenti.TLabel").pack(side="left")
        ttk.Button(barra, text="Chiudi", style="Primario.TButton",
                   command=self.destroy).pack(side="right")

        self.bind("<Escape>", lambda _evento: self.destroy())
        self.update_idletasks()
        larghezza = min(1180, max(820, genitore.winfo_width() + 120))
        altezza = min(760, max(520, genitore.winfo_height() + 40))
        x = genitore.winfo_rootx() + max(0, (genitore.winfo_width() - larghezza) // 2)
        y = genitore.winfo_rooty() + max(0, (genitore.winfo_height() - altezza) // 2)
        self.geometry(f"{larghezza}x{altezza}+{max(0, x)}+{max(0, y)}")

    def _pannello_testo(self, pannello, colonna):
        cornice = tk.Frame(pannello, bg=COLORI["superficie"], highlightthickness=1,
                           highlightbackground=COLORI["bordo"])
        cornice.grid(row=1, column=colonna, sticky="nsew",
                     padx=(12 if colonna == 0 else 6, 12 if colonna == 1 else 6),
                     pady=(0, 12))
        cornice.columnconfigure(0, weight=1)
        cornice.rowconfigure(0, weight=1)
        testo = tk.Text(
            cornice, wrap="word", font=FONT_TESTO, relief="flat", state="disabled",
            bg="#FFFFFF", fg=COLORI["testo"], padx=12, pady=10,
            selectbackground=COLORI["selezione"], selectforeground=COLORI["testo"],
            highlightthickness=0, bd=0)
        scorri = ttk.Scrollbar(cornice, orient="vertical", command=testo.yview)
        testo.configure(yscrollcommand=scorri.set)
        testo.grid(row=0, column=0, sticky="nsew")
        scorri.grid(row=0, column=1, sticky="ns")
        testo.tag_configure("rimosso", background=COLORI["diff_rimosso_sfondo"],
                            foreground=COLORI["diff_rimosso_testo"])
        testo.tag_configure("aggiunto", background=COLORI["diff_aggiunto_sfondo"],
                            foreground=COLORI["diff_aggiunto_testo"])
        return testo

    def _popola(self, widget, righe, operazioni, originale):
        widget.configure(state="normal")
        for tag, i1, i2, j1, j2 in operazioni:
            if originale:
                righe_blocco = righe[i1:i2]
                tag_blocco = None if tag == "equal" else "rimosso"
            else:
                righe_blocco = righe[j1:j2]
                tag_blocco = None if tag == "equal" else "aggiunto"
            if not righe_blocco:
                continue
            # Un solo insert per blocco: molto piu' rapido sui diff grandi.
            blocco = "".join(riga + "\n" for riga in righe_blocco)
            widget.insert("end", blocco, (tag_blocco,) if tag_blocco else ())
        if not righe:
            widget.insert("end", "(testo vuoto)\n")
        widget.configure(state="disabled")


def dati_statistiche(uscita):
    """Dati del riepilogo del lotto (mappa, revisione, tabella): fonte unica di GUI ed export."""
    uscita = Path(uscita)
    mappa = lotto.leggi_mappa(uscita / lotto.FILE_MAPPA)
    codici = [riga["codice"] for riga in mappa.values()]
    stati = lotto.stati_prove(uscita / CARTELLA_REVISIONE, codici)
    pronta = sum(1 for stato in stati.values() if stato == "pronta")
    esclusa = sum(1 for stato in stati.values() if stato == "esclusa")
    tabella = uscita / lotto.FILE_VALUTAZIONI
    riepilogo = None
    if tabella.is_file():
        try:
            riepilogo = trascodifica.riepilogo_tabella(leggi_righe_csv(tabella))
        except (OSError, RuntimeError, csv.Error):
            riepilogo = None
    return {
        "prove": len(mappa),
        "pronta": pronta,
        "esclusa": esclusa,
        "mancante": len(codici) - pronta - esclusa,
        "da_abbinare": sum(1 for riga in mappa.values()
                           if (riga.get("studente") or "").strip().upper() == "DA_ABBINARE"),
        "bundle": (uscita / lotto.FILE_BUNDLE).exists(),
        "tabella": tabella.is_file(),
        "riepilogo": riepilogo,
    }


def _media_voti(voti):
    if not voti:
        return "-"
    return trascodifica._formatta_voto(sum(voti) / len(voti))


def esporta_statistiche_html(uscita):
    """Rapporto HTML stampabile con riepilogo, stati delle prove e voti del docente."""
    uscita = Path(uscita)
    dati = dati_statistiche(uscita)
    riepilogo = dati["riepilogo"] or {}
    voti = riepilogo.get("voti_docente", [])
    gruppi = {}
    for voto in voti:
        gruppi[round(voto, 2)] = gruppi.get(round(voto, 2), 0) + 1

    def esc(testo):
        return html_escape(str(testo))

    def barre(righe, colore):
        massimo = max((valore for _etichetta, valore in righe), default=0) or 1
        pezzi = []
        for etichetta, valore in righe:
            percentuale = int(valore / massimo * 100)
            pezzi.append(
                "<div class='barra'>"
                f"<span class='et'>{esc(etichetta)}</span>"
                f"<span class='pista'><span class='valore' style='width:{percentuale}%;"
                f"background:{colore}'></span></span>"
                f"<span class='num'>{valore}</span></div>")
        return "\n".join(pezzi)

    barre_stati = barre([
        ("Pronta per la revisione", dati["pronta"]),
        ("Da abbinare", dati["da_abbinare"]),
        ("Esclusa dal lotto", dati["esclusa"]),
        ("Manca il testo", dati["mancante"]),
    ], "#0E7C5B")
    barre_voti = barre(
        [(f"voto {trascodifica._formatta_voto(voto)}", numero)
         for voto, numero in sorted(gruppi.items())],
        "#1F5A63") or "<p>Nessun voto del docente nella tabella.</p>"

    righe_info = [
        ("Prove in mappa", dati["prove"]),
        ("File per l'IA", "presente" if dati["bundle"] else "assente"),
        ("Tabella voti", "presente" if dati["tabella"] else "assente"),
        ("Voti del docente",
         (f"{len(voti)} validi (media {_media_voti(voti)}), "
          f"{riepilogo.get('voti_docente_non_validi', 0)} non numerici")),
        ("Proposte IA",
         (f"{len(riepilogo.get('voti_ia', []))} "
          f"(media {_media_voti(riepilogo.get('voti_ia', []))})")),
        ("Confermate / modificate",
         f"{riepilogo.get('confermati', 0)} / {riepilogo.get('modificati', 0)}"),
    ]
    documento = (
        "<!DOCTYPE html><html lang='it'><head><meta charset='utf-8'>"
        "<meta name='viewport' content='width=device-width, initial-scale=1'>"
        "<title>Statistiche del lotto</title><style>"
        "body{font-family:Segoe UI,Arial,sans-serif;max-width:820px;margin:24px auto;"
        "padding:0 16px;background:#F2F0E9;color:#1B2422;line-height:1.5;}"
        "h1{font-size:22px;color:#0D262B;border-bottom:3px solid #C08A2E;padding-bottom:6px;}"
        "h2{font-size:15px;color:#0D262B;margin-top:24px;}"
        "dl{display:grid;grid-template-columns:max-content 1fr;gap:4px 16px;"
        "background:#FFFFFF;border:1px solid #DCE1DA;padding:14px 16px;}"
        "dt{color:#5E675F;}dd{margin:0;font-weight:600;}"
        ".barra{display:flex;align-items:center;gap:10px;margin:4px 0;}"
        ".et{width:190px;color:#5E675F;}"
        ".pista{flex:1;background:#F8F6EF;border:1px solid #DCE1DA;height:14px;}"
        ".valore{display:block;height:100%;}"
        ".num{width:38px;text-align:right;font-weight:600;}"
        "footer{margin-top:24px;color:#5E675F;font-size:12px;}"
        "@media print{body{background:#FFFFFF;margin:0;max-width:none;}}"
        "</style></head><body>"
        "<h1>Statistiche del lotto</h1>"
        f"<p>{esc(uscita)}<br>Generato il {time.strftime('%d/%m/%Y %H:%M')}.</p>"
        "<dl>" + "".join(f"<dt>{esc(chiave)}</dt><dd>{esc(valore)}</dd>"
                          for chiave, valore in righe_info) + "</dl>"
        "<h2>Stato delle prove</h2>" + barre_stati
        + "<h2>Voti del docente</h2>" + barre_voti
        + f"<footer>Rapporto locale generato da Prove anonimizzate v{VERSIONE}: "
          "contiene solo conteggi, nessun nome.</footer>"
          "</body></html>")
    destinazione = uscita / lotto.FILE_STATISTICHE_HTML
    scrivi_testo_sicuro(destinazione, documento)
    return destinazione


class FinestraStatistiche(tk.Toplevel):
    """Riepilogo visivo del lotto: stati delle prove, voti del docente e proposte IA.

    Tutti i dati vengono dal disco locale (mappa, revisione/ e tabella); nessun grafico
    esterno: le barre sono disegnate su Canvas con la sola libreria standard.
    """

    LARGHEZZA_BARRA = 300
    LARGHEZZA_ETICHETTA = 150
    PASSO_RIGA = 26

    def __init__(self, genitore, uscita):
        super().__init__(genitore)
        self.title("Statistiche del lotto")
        self.minsize(600, 460)
        self.configure(bg=COLORI["sfondo"])
        self.transient(genitore)
        self.uscita = Path(uscita)
        # Le misure del grafico seguono lo zoom dell'interfaccia (1.0 = 100%).
        self.LARGHEZZA_BARRA = _px_zoom(self, self.LARGHEZZA_BARRA)
        self.LARGHEZZA_ETICHETTA = _px_zoom(self, self.LARGHEZZA_ETICHETTA)
        self.PASSO_RIGA = _px_zoom(self, self.PASSO_RIGA)
        _testata_finestra(
            self, "Statistiche del lotto",
            "Riepilogo locale di prove, testi in revisione e tabella voti",
            etichetta="Solo locale", colore_etichetta=COLORI["testo_tenue"])

        esterno = ttk.Frame(self, padding=(20, 16, 20, 16))
        esterno.pack(fill="both", expand=True)
        self.lbl_riepilogo = tk.Label(
            esterno, text="", bg=COLORI["sfondo"], fg=COLORI["testo"], justify="left",
            anchor="w", font=FONT_BASE)
        self.lbl_riepilogo.pack(fill="x", pady=(0, 12))

        self.canvas_stati = self._nuovo_canvas(esterno, "Stato delle prove")
        self.canvas_voti = self._nuovo_canvas(
            esterno, "Voti del docente (proposte IA a confronto)")

        barra = ttk.Frame(esterno)
        barra.pack(fill="x", pady=(6, 0))
        ttk.Button(barra, text="Aggiorna", style="Secondario.TButton",
                   command=self._aggiorna).pack(side="left")
        ttk.Button(barra, text="Esporta HTML", style="Secondario.TButton",
                   command=self._esporta_html).pack(side="left", padx=(8, 0))
        ttk.Button(barra, text="Chiudi", style="Primario.TButton",
                   command=self.destroy).pack(side="right")
        self.lbl_esito = tk.Label(barra, text="", bg=COLORI["sfondo"],
                                  fg=COLORI["testo_tenue"], font=FONT_PICCOLO)
        self.lbl_esito.pack(side="left", padx=(12, 0))
        self._aggiorna()

    def _nuovo_canvas(self, genitore, titolo):
        etichetta = tk.Label(genitore, text=titolo, bg=COLORI["sfondo"],
                             fg=COLORI["primario_scuro"], font=FONT_PICCOLO_BOLD, anchor="w")
        etichetta.pack(fill="x", pady=(4, 4))
        canvas = tk.Canvas(genitore, bg=COLORI["superficie"],
                           highlightthickness=1, highlightbackground=COLORI["bordo"],
                           height=40)
        canvas.pack(fill="x", pady=(0, 12))
        return canvas

    def _disegna_barre(self, canvas, dati, colore):
        """Barre orizzontali con etichetta e valore, disegnate su Canvas."""
        canvas.delete("all")
        canvas.configure(height=14 + self.PASSO_RIGA * max(1, len(dati)))
        massimo = max((valore for _etichetta, valore in dati), default=0) or 1
        for indice, (etichetta, valore) in enumerate(dati):
            y = 8 + indice * self.PASSO_RIGA
            canvas.create_text(8, y + 7, text=etichetta, anchor="w",
                               font=FONT_PICCOLO, fill=COLORI["testo"])
            canvas.create_rectangle(
                self.LARGHEZZA_ETICHETTA, y,
                self.LARGHEZZA_ETICHETTA + self.LARGHEZZA_BARRA, y + 14,
                fill=COLORI["superficie_alt"], outline=COLORI["bordo"])
            if valore:
                lunghezza = max(2, int(valore / massimo * self.LARGHEZZA_BARRA))
                canvas.create_rectangle(
                    self.LARGHEZZA_ETICHETTA, y,
                    self.LARGHEZZA_ETICHETTA + lunghezza, y + 14,
                    fill=colore, outline=colore)
            canvas.create_text(
                self.LARGHEZZA_ETICHETTA + self.LARGHEZZA_BARRA + 10, y + 7,
                text=str(valore), anchor="w", font=FONT_PICCOLO_BOLD,
                fill=COLORI["testo_tenue"])

    @staticmethod
    def _gruppi_voti(voti):
        gruppi = {}
        for voto in voti:
            gruppi[round(voto, 2)] = gruppi.get(round(voto, 2), 0) + 1
        return gruppi

    def _aggiorna(self):
        """Rilegge mappa, revisione e tabella e ridisegna riepilogo e grafici."""
        dati = dati_statistiche(self.uscita)
        riepilogo = dati["riepilogo"]
        righe = [f"Prove in mappa: {dati['prove']}",
                 f"File per l'IA: {'presente' if dati['bundle'] else 'assente'}",
                 f"Tabella voti: {'presente' if dati['tabella'] else 'assente'}"]
        if riepilogo:
            righe.append(
                f"Voti del docente: {len(riepilogo['voti_docente'])} validi "
                f"(media {_media_voti(riepilogo['voti_docente'])}), "
                f"{riepilogo['voti_docente_non_validi']} non numerici")
            righe.append(
                f"Proposte IA: {len(riepilogo['voti_ia'])} "
                f"(media {_media_voti(riepilogo['voti_ia'])}); "
                f"{riepilogo['confermati']} confermate, {riepilogo['modificati']} modificate")
        self.lbl_riepilogo.configure(text="\n".join(righe))

        self._disegna_barre(self.canvas_stati, [
            ("Pronta per la revisione", dati["pronta"]),
            ("Da abbinare", dati["da_abbinare"]),
            ("Esclusa dal lotto", dati["esclusa"]),
            ("Manca il testo", dati["mancante"]),
        ], COLORI["ok"])

        gruppi = self._gruppi_voti(riepilogo["voti_docente"] if riepilogo else [])
        if gruppi:
            dati_barre = [(f"voto {trascodifica._formatta_voto(voto)}", numero)
                          for voto, numero in sorted(gruppi.items())]
        else:
            dati_barre = [("Nessun voto del docente", 0)]
        self._disegna_barre(self.canvas_voti, dati_barre, COLORI["primario"])
        _mano_sui_pulsanti(self)

    def _esporta_html(self):
        """Salva un rapporto HTML stampabile delle statistiche correnti."""
        try:
            destinazione = esporta_statistiche_html(self.uscita)
        except OSError as errore:
            messagebox.showerror("Esportazione non riuscita", str(errore), parent=self)
            return
        self.lbl_esito.configure(text=f"Rapporto salvato: {destinazione.name}")


def _dimensione_leggibile(byte):
    """Dimensione file breve e leggibile (es. 812 byte, 12 KB, 1,4 MB)."""
    if byte >= 1_000_000:
        return f"{byte / 1_000_000:.1f} MB".replace(".", ",")
    if byte >= 1_000:
        return f"{byte / 1_000:.0f} KB"
    return f"{byte} byte"


class FinestraBackup(tk.Toplevel):
    """Elenco dei backup del lotto (tabella e mappa) con anteprima e ripristino in un clic."""

    def __init__(self, genitore, uscita, al_ripristino=None):
        super().__init__(genitore)
        self.title("Backup del lotto")
        self.minsize(820, 540)
        self.configure(bg=COLORI["sfondo"])
        self.transient(genitore)
        self.uscita = Path(uscita)
        self.al_ripristino = al_ripristino
        self._voci = []
        _testata_finestra(
            self, "Backup del lotto",
            "Copie di tabella e mappa salvate in backup/ prima di ogni ricalcolo o ripristino",
            etichetta="Solo locale", colore_etichetta=COLORI["testo_tenue"])

        esterno = ttk.Frame(self, padding=(20, 16, 20, 16))
        esterno.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(
            esterno, columns=("tipo", "file", "data", "dimensione"),
            show="headings", height=7, selectmode="browse")
        for colonna, titolo, larghezza in (
                ("tipo", "Tipo", 80), ("file", "File di backup", 340),
                ("data", "Data e ora", 160), ("dimensione", "Dimensione", 100)):
            self.tree.heading(colonna, text=titolo)
            self.tree.column(colonna, width=_px_zoom(self, larghezza), anchor="w")
        self.tree.pack(fill="both", expand=True)
        self.tree.tag_configure("dispari", background=COLORI["superficie_alt"])
        self.tree.bind("<<TreeviewSelect>>", lambda _evento: self._mostra_anteprima())
        self.tree.bind("<Double-1>", lambda _evento: self._ripristina())

        anteprima = ttk.Frame(esterno, style="Card.TFrame")
        anteprima.pack(fill="both", expand=True, pady=(10, 10))
        self.testo = tk.Text(
            anteprima, height=10, wrap="word", font=FONT_PICCOLO, relief="flat",
            bg="#FFFFFF", fg=COLORI["testo"], padx=12, pady=10, state="disabled",
            selectbackground=COLORI["selezione"], selectforeground=COLORI["testo"],
            highlightthickness=1, highlightbackground=COLORI["bordo"])
        scorri = ttk.Scrollbar(anteprima, command=self.testo.yview)
        self.testo.configure(yscrollcommand=scorri.set)
        self.testo.pack(side="left", fill="both", expand=True)
        scorri.pack(side="right", fill="y")

        barra = ttk.Frame(esterno)
        barra.pack(fill="x")
        ttk.Button(barra, text="Ripristina selezionato", style="Primario.TButton",
                   command=self._ripristina).pack(side="left")
        ttk.Button(barra, text="Aggiorna elenco", style="Secondario.TButton",
                   command=self._carica).pack(side="left", padx=(8, 0))
        ttk.Button(barra, text="Confronta con l'attuale", style="Secondario.TButton",
                   command=self._confronta).pack(side="left", padx=(8, 0))
        ttk.Button(barra, text="Chiudi", style="Secondario.TButton",
                   command=self.destroy).pack(side="right")
        self.lbl_conteggio = tk.Label(barra, text="", bg=COLORI["sfondo"],
                                      fg=COLORI["testo_tenue"], font=FONT_PICCOLO)
        self.lbl_conteggio.pack(side="right", padx=(0, 12))
        self._carica()
        _mano_sui_pulsanti(self)

    def _carica(self):
        """Rilegge backup/ (tabella e mappa) e riempie l'elenco dal piu' recente."""
        for elemento in self.tree.get_children():
            self.tree.delete(elemento)
        voci = [(percorso, "Tabella")
                for percorso in trascodifica.elenco_backup_tabella(self.uscita)]
        voci += [(percorso, "Mappa") for percorso in lotto.elenco_backup_mappa(self.uscita)]

        def _data(voce):
            try:
                return voce[0].stat().st_mtime
            except OSError:
                return 0.0

        self._voci = []
        for percorso, tipo in sorted(voci, key=_data, reverse=True):
            try:
                stato = percorso.stat()
            except OSError:
                continue
            self._voci.append((tipo, percorso))
            self.tree.insert(
                "", "end",
                values=(tipo, percorso.name,
                        time.strftime("%d/%m/%Y %H:%M:%S", time.localtime(stato.st_mtime)),
                        _dimensione_leggibile(stato.st_size)),
                tags=("dispari",) if len(self._voci) % 2 == 0 else ())
        figli = self.tree.get_children()
        if figli:
            self.tree.selection_set(figli[0])
            self.tree.focus(figli[0])
        self.lbl_conteggio.configure(text=f"Backup disponibili: {len(self._voci)}")

    def _voce_scelta(self):
        selezione = self.tree.selection()
        if not selezione:
            return None
        indice = self.tree.index(selezione[0])
        return self._voci[indice] if 0 <= indice < len(self._voci) else None

    def _mostra_anteprima(self):
        voce = self._voce_scelta()
        self.testo.configure(state="normal")
        self.testo.delete("1.0", "end")
        if voce is not None:
            tipo, percorso = voce
            try:
                if tipo == "Tabella":
                    contenuto = trascodifica.testo_anteprima_tabella(percorso, massimo_righe=20)
                else:
                    contenuto = leggi_testo_limitato(percorso, lotto.MAX_FILE_CSV, "backup mappa")
            except (OSError, RuntimeError, ValueError) as errore:
                contenuto = f"(backup non leggibile: {errore})"
            self.testo.insert("1.0", contenuto)
        self.testo.configure(state="disabled")

    @staticmethod
    def _righe_confronto(righe):
        campi = ("codice", "studente", "voto_proposto_ia", "voto_docente",
                 "decisione_docente", "note_docente", "feedback_finale")
        return "\n".join(
            ";".join((riga.get(campo) or "").strip() for campo in campi) for riga in righe)

    def _confronta(self):
        """Diff affiancato tra il backup scelto (a sinistra) e lo stato attuale."""
        voce = self._voce_scelta()
        if voce is None:
            messagebox.showinfo("Backup", "Scegli un backup dall'elenco.", parent=self)
            return
        tipo, percorso = voce
        try:
            if tipo == "Tabella":
                vecchia = self._righe_confronto(leggi_righe_csv(percorso))
                attuale = self._righe_confronto(
                    leggi_righe_csv(self.uscita / lotto.FILE_VALUTAZIONI))
                etichette = ("Backup tabella", "Tabella attuale")
            else:
                vecchia = leggi_testo_limitato(percorso, lotto.MAX_FILE_CSV, "backup mappa")
                mappa = self.uscita / lotto.FILE_MAPPA
                attuale = (leggi_testo_limitato(mappa, lotto.MAX_FILE_CSV, "mappa")
                           if mappa.is_file() else "")
                etichette = ("Backup mappa", "Mappa attuale")
        except (OSError, RuntimeError, csv.Error) as errore:
            messagebox.showerror("Confronto non riuscito", str(errore), parent=self)
            return
        finestra = FinestraDiff(
            self, vecchia, attuale, titolo=f"Confronto: {etichette[0]} vs attuale",
            etichette=etichette,
            sottotitolo="Confronto locale tra il backup scelto e lo stato attuale")
        finestra.focus_set()

    def _ripristina(self):
        """Ripristina il backup scelto (lo stato attuale viene prima salvato)."""
        voce = self._voce_scelta()
        if voce is None:
            messagebox.showinfo("Backup", "Scegli un backup dall'elenco.", parent=self)
            return
        tipo, percorso = voce
        if not messagebox.askyesno(
                "Ripristina da backup",
                f"Ripristinare {tipo.lower()} da:\n{percorso.name}?\n\n"
                "Lo stato attuale verra' prima salvato in backup/.",
                parent=self):
            return
        try:
            if tipo == "Tabella":
                esito = trascodifica.ripristina_backup_tabella(self.uscita, percorso)
                info = {"tipo": "tabella", "backup_scelto": esito["backup_scelto"]}
            else:
                ripristinata = lotto.ripristina_mappa_da_backup(self.uscita, percorso)
                info = {"tipo": "mappa", "backup_scelto": percorso,
                        "ripristinato": ripristinata}
        except (OSError, RuntimeError, ValueError) as errore:
            messagebox.showerror("Ripristino non riuscito", str(errore), parent=self)
            return
        if self.al_ripristino:
            self.al_ripristino(info)
        self.destroy()


class FinestraTabella(tk.Toplevel):
    """Vista strutturata della tabella voti: righe filtrabili e dettaglio per studente."""

    COLONNE = (
        ("codice", "Codice", 70),
        ("studente", "Studente", 180),
        ("voto_ia", "Voto IA", 70),
        ("voto_docente", "Voto docente", 95),
        ("decisione", "Decisione", 110),
        ("stato", "Stato", 150),
    )
    CAMPI_DETTAGLIO = (
        ("Errori", "errori"), ("Omissioni", "omissioni"),
        ("Punti di forza", "punti_di_forza"), ("Feedback proposto", "feedback_proposto"),
        ("Feedback finale", "feedback_finale"), ("Motivazione voto", "motivazione_voto"),
        ("Note docente", "note_docente"),
    )

    def __init__(self, genitore, percorso, righe=None):
        super().__init__(genitore)
        self.percorso = Path(percorso)
        self.title(f"Tabella - {self.percorso.name}")
        self.minsize(880, 560)
        self.configure(bg=COLORI["sfondo"])
        self.transient(genitore)
        self._righe = []
        _testata_finestra(
            self, "Tabella delle valutazioni", str(self.percorso),
            etichetta="Solo locale", colore_etichetta=COLORI["testo_tenue"])

        esterno = ttk.Frame(self, padding=(20, 16, 20, 16))
        esterno.pack(fill="both", expand=True)
        strumenti = ttk.Frame(esterno, style="Strumenti.TFrame", padding=(14, 10))
        strumenti.pack(fill="x", pady=(0, 10))
        ttk.Label(strumenti, text="Filtra", style="EtichettaStrumenti.TLabel").pack(
            side="left", padx=(0, 8))
        self.var_filtro = tk.StringVar()
        self.ent_filtro = ttk.Entry(strumenti, textvariable=self.var_filtro, width=28)
        self.ent_filtro.pack(side="left")
        self.ent_filtro.bind("<Escape>", lambda _evento: self.var_filtro.set(""))
        self._timer_filtro = None
        self.bind("<Destroy>", self._annulla_timer_filtro, add="+")
        self.var_filtro.trace_add("write", lambda *_argomenti: self._pianifica_filtro())
        self.lbl_riepilogo = ttk.Label(strumenti, text="", style="Cerca.TLabel")
        self.lbl_riepilogo.pack(side="right")

        pannello = ttk.Panedwindow(esterno, orient="vertical")
        pannello.pack(fill="both", expand=True)
        elenco = ttk.Frame(pannello, style="Card.TFrame")
        self.tree = ttk.Treeview(
            elenco, columns=tuple(colonna for colonna, _titolo, _larghezza in self.COLONNE),
            show="headings", selectmode="browse")
        for colonna, titolo, larghezza in self.COLONNE:
            self.tree.heading(colonna, text=titolo)
            self.tree.column(colonna, width=_px_zoom(self, larghezza), anchor="w")
        self.tree.pack(side="left", fill="both", expand=True)
        scorri = ttk.Scrollbar(elenco, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scorri.set)
        scorri.pack(side="right", fill="y")
        self.tree.tag_configure("dispari", background=COLORI["superficie_alt"])
        self.tree.bind("<<TreeviewSelect>>", lambda _evento: self._mostra_dettaglio())
        pannello.add(elenco, weight=3)

        dettaglio = ttk.Frame(pannello, style="Card.TFrame")
        self.testo_dettaglio = tk.Text(
            dettaglio, height=8, wrap="word", font=FONT_PICCOLO, relief="flat",
            bg="#FFFFFF", fg=COLORI["testo"], padx=12, pady=10, state="disabled",
            selectbackground=COLORI["selezione"], selectforeground=COLORI["testo"],
            highlightthickness=1, highlightbackground=COLORI["bordo"])
        self.testo_dettaglio.pack(side="left", fill="both", expand=True)
        scorri_dettaglio = ttk.Scrollbar(dettaglio, command=self.testo_dettaglio.yview)
        self.testo_dettaglio.configure(yscrollcommand=scorri_dettaglio.set)
        scorri_dettaglio.pack(side="right", fill="y")
        pannello.add(dettaglio, weight=2)

        barra = ttk.Frame(esterno)
        barra.pack(fill="x", pady=(10, 0))
        ttk.Button(barra, text="Ricarica", style="Secondario.TButton",
                   command=self._ricarica).pack(side="left")
        ttk.Button(barra, text="Chiudi", style="Primario.TButton",
                   command=self.destroy).pack(side="right")
        self._imposta_righe(righe if righe is not None else self._leggi())
        _mano_sui_pulsanti(self)

    def _leggi(self):
        try:
            return leggi_righe_csv(self.percorso)
        except (OSError, RuntimeError, csv.Error) as errore:
            self.lbl_riepilogo.configure(text=f"Lettura non riuscita: {errore}")
            return []

    def _ricarica(self):
        self._imposta_righe(self._leggi())

    def _imposta_righe(self, righe):
        self._righe = list(righe)
        self._popola()

    @staticmethod
    def _stato_riga(riga):
        voto = bool((riga.get("voto_docente") or "").strip())
        decisione = bool((riga.get("decisione_docente") or "").strip())
        if voto and decisione:
            return "completa"
        if voto:
            return "senza decisione"
        if decisione:
            return "senza voto"
        return "da compilare"

    def _annulla_timer_filtro(self, _evento=None):
        if self._timer_filtro is not None:
            with contextlib.suppress(tk.TclError):
                self.after_cancel(self._timer_filtro)
            self._timer_filtro = None

    def _pianifica_filtro(self):
        """Filtra dopo 150 ms: su 1000 righe il popolamento costa ~44 ms, non va ripetuto a ogni tasto."""
        self._annulla_timer_filtro()
        try:
            self._timer_filtro = self.after(150, self._filtro_programmato)
        except tk.TclError:
            self._timer_filtro = None

    def _filtro_programmato(self):
        # Se invocata a mano mentre un timer e' ancora pendente, annullalo:
        # altrimenti scatterebbe dopo la chiusura della finestra (errore Tcl).
        with contextlib.suppress(tk.TclError):
            if self._timer_filtro is not None:
                self.after_cancel(self._timer_filtro)
        self._timer_filtro = None
        self._popola()

    def _popola(self):
        for elemento in self.tree.get_children():
            self.tree.delete(elemento)
        filtro = senza_accenti(self.var_filtro.get().strip()).casefold()
        mostrate = 0
        for indice, riga in enumerate(self._righe):
            valori = (
                (riga.get("codice") or "").strip(),
                " ".join((riga.get("studente") or "").split()),
                trascodifica._ripristina_cella(riga.get("voto_proposto_ia")).strip(),
                trascodifica._ripristina_cella(riga.get("voto_docente")).strip(),
                trascodifica._ripristina_cella(riga.get("decisione_docente")).strip(),
                self._stato_riga(riga),
            )
            if filtro and filtro not in senza_accenti(" ".join(valori)).casefold():
                continue
            self.tree.insert("", "end", iid=str(indice), values=valori,
                             tags=("dispari",) if mostrate % 2 else ())
            mostrate += 1
        self.lbl_riepilogo.configure(
            text=(f"{mostrate} di {len(self._righe)} righe" if filtro
                  else f"{len(self._righe)} righe"))
        primo = self.tree.get_children()
        if primo:
            self.tree.selection_set(primo[0])
        else:
            self._mostra_dettaglio()

    def _mostra_dettaglio(self):
        selezione = self.tree.selection()
        self.testo_dettaglio.configure(state="normal")
        self.testo_dettaglio.delete("1.0", "end")
        if selezione:
            riga = self._righe[int(selezione[0])]
            testate = [f"{(riga.get('codice') or '').strip()} - "
                       f"{' '.join((riga.get('studente') or '').split())}".strip(" -"),
                       ""]
            for etichetta, campo in self.CAMPI_DETTAGLIO:
                valore = trascodifica._ripristina_cella(riga.get(campo))
                if valore:
                    testate += [f"{etichetta}:", valore, ""]
            self.testo_dettaglio.insert("1.0", "\n".join(testate).rstrip() + "\n")
        self.testo_dettaglio.configure(state="disabled")


LIVELLI_CONTROLLO = {"ok": "OK", "attenzione": "Attenzione", "problema": "Da fare"}


def _righe_testo(numero, singolare="riga", plurale="righe"):
    """Accordo singolare/plurale per i conteggi mostrati nei controlli."""
    return f"{numero} {singolare if numero == 1 else plurale}"


def dati_controllo(uscita, classe=None, proponi_voto=None, elenco=None):
    """Controlli prima di condividere il file per l'IA e prima di chiudere il lotto.

    Restituisce un elenco di voci {"livello", "titolo", "dettaglio", "consiglio"} con
    livello "ok", "attenzione" o "problema". Legge solo file locali del lotto.
    """
    uscita = Path(uscita)
    voci = []

    def aggiungi(livello, titolo, dettaglio, consiglio=""):
        voci.append({"livello": livello, "titolo": titolo,
                     "dettaglio": dettaglio, "consiglio": consiglio})

    percorso_mappa = uscita / lotto.FILE_MAPPA
    try:
        mappa = lotto.leggi_mappa(percorso_mappa)
    except (OSError, RuntimeError):
        mappa = {}
    codici = [riga["codice"] for riga in mappa.values()]
    cifrata = (uscita / lotto.FILE_MAPPA_CIFRATA).is_file()
    stati = lotto.stati_prove(uscita / CARTELLA_REVISIONE, codici) if codici else {}
    pronte = sum(1 for stato in stati.values() if stato == "pronta")
    escluse = sum(1 for stato in stati.values() if stato == "esclusa")
    mancanti = len(codici) - pronte - escluse
    if not codici and cifrata:
        aggiungi("problema", "Prove",
                 "Mappa cifrata: le prove non sono visibili.",
                 "Premi 'Decifra mappa' con la password.")
    elif not codici:
        aggiungi("problema", "Prove", "Nessuna prova in mappa.",
                 "Premi '1) Anonimizza le prove'.")
    elif mancanti > 0:
        aggiungi("problema", "Testi in revisione",
                 f"{_righe_testo(mancanti, 'prova senza testo', 'prove senza testo')} "
                 f"in revisione/ (pronte {pronte}, escluse {escluse}).",
                 "Esegui di nuovo il punto 1.")
    else:
        aggiungi("ok", "Testi in revisione",
                 f"{pronte} testi pronti, {escluse} escluse dal docente.")
    if pronte and not cifrata:
        try:
            esito_scan = lotto.scansione_privacy(uscita, classe=classe, elenco=elenco)
        except (OSError, RuntimeError):
            aggiungi("attenzione", "Nomi e dati nei testi",
                     "Scansione non riuscita (classe.txt o termini extra illeggibili).",
                     "Controlla i percorsi e riprova.")
        else:
            trovate = esito_scan["segnalazioni"]
            if trovate:
                coinvolti = sorted({voce["codice"] for voce in trovate})
                elenco_codici = ", ".join(coinvolti[:5]) + (" ..." if len(coinvolti) > 5 else "")
                aggiungi("problema", "Nomi e dati nei testi",
                         f"{_righe_testo(len(trovate), 'elemento', 'elementi')} in "
                         f"{_righe_testo(len(coinvolti), 'testo', 'testi')}: {elenco_codici}.",
                         "Apri 'Scansiona privacy' e correggi.")
            else:
                extra = " o termine extra" if elenco else ""
                aggiungi("ok", "Nomi e dati nei testi",
                         f"Nessun nome, dato personale{extra} nei testi.")
    da_abbinare = [riga["codice"] for riga in mappa.values()
                   if (riga.get("studente") or "").strip().upper() == "DA_ABBINARE"]
    if da_abbinare:
        elenco = ", ".join(da_abbinare[:6]) + (" ..." if len(da_abbinare) > 6 else "")
        aggiungi("attenzione", "Abbinamenti",
                 f"{len(da_abbinare)} codici da abbinare: {elenco}.",
                 "Riga -> 'Studente...'.")
    elif codici:
        aggiungi("ok", "Abbinamenti", "Ogni codice e' abbinato a uno studente.")

    percorso_bundle = uscita / lotto.FILE_BUNDLE
    if percorso_bundle.is_file():
        try:
            testo_bundle = leggi_testo_limitato(percorso_bundle, lotto.MAX_TESTO_BUNDLE,
                                                "file per l'IA")
        except (OSError, RuntimeError):
            testo_bundle = ""
        if proponi_voto is not None:
            ha_voto = bundle_chiede_voto(percorso_bundle)
            if ha_voto is not None and ha_voto != bool(proponi_voto):
                aggiungi("attenzione", "File per l'IA",
                         "Non allineato alla casella 'proposta di voto'.",
                         "Rigeneralo con il punto 2.")
            else:
                aggiungi("ok", "File per l'IA",
                         "Allineato alla casella 'proposta di voto'.")
        else:
            aggiungi("ok", "File per l'IA", "Creato.")
        nomi = []
        classe_leggibile = False
        if classe:
            try:
                percorso_classe = Path(classe)
                classe_leggibile = percorso_classe.is_file()
                if classe_leggibile:
                    nomi = lotto.trova_studenti(testo_bundle,
                                                lotto.carica_classe(percorso_classe))
            except (OSError, ValueError, RuntimeError):
                classe_leggibile = False
        residui = anonimizza.dati_personali_residui(testo_bundle)
        if nomi:
            elenco = ", ".join(nomi[:4]) + (" ..." if len(nomi) > 4 else "")
            aggiungi("problema", "Dati nel file per l'IA",
                     "Nomi della classe nel file: " + elenco + ".",
                     "Correggi revisione/, rigenera il punto 2.")
        elif residui:
            esempi = ", ".join(f"{categoria}: {valore}" for categoria, valore in residui[:3])
            aggiungi("problema", "Dati nel file per l'IA",
                     f"Dati personali residui: {esempi}.",
                     "Correggi revisione/, rigenera il punto 2.")
        elif not classe_leggibile:
            aggiungi("attenzione", "Dati nel file per l'IA",
                     "Controllo dei nomi non eseguito (classe.txt).",
                     "Indica classe.txt e aggiorna.")
        else:
            aggiungi("ok", "Dati nel file per l'IA",
                     "Nessun nome della classe o dato personale residuo.")
    else:
        aggiungi("problema" if pronte else "attenzione", "File per l'IA",
                 "Non ancora creato.",
                 "Conferma la revisione e premi il punto 2.")

    percorso_tabella = uscita / lotto.FILE_VALUTAZIONI
    if not percorso_tabella.is_file():
        aggiungi("attenzione", "Tabella voti", "Non ancora creata.",
                 "Incolla la risposta dell'IA e premi '3) Crea la tabella finale'.")
    else:
        try:
            righe = leggi_righe_csv(percorso_tabella)
        except (OSError, RuntimeError, csv.Error):
            righe = None
        if righe is None:
            aggiungi("problema", "Tabella voti", "Tabella non leggibile.",
                     "Rigenerala con il punto 3 (la tabella attuale va in backup/).")
        elif not righe:
            aggiungi("attenzione", "Tabella voti", "La tabella non contiene righe.",
                     "Ricreala con il punto 3.")
        else:
            riepilogo = trascodifica.riepilogo_tabella(righe)
            senza_esito = sum(1 for riga in righe
                              if (riga.get("errori") or "").strip() == trascodifica.NESSUNA_RISPOSTA)
            questioni = []
            if senza_esito:
                questioni.append(
                    f"{_righe_testo(senza_esito)} senza esito dalla risposta IA")
            if riepilogo["voti_docente_non_validi"]:
                questioni.append(f"{riepilogo['voti_docente_non_validi']} voti non numerici")
            if riepilogo["decisione_senza_voto"]:
                questioni.append(
                    f"{riepilogo['decisione_senza_voto']} con decisione ma senza voto")
            if riepilogo["voto_senza_decisione"]:
                questioni.append(
                    f"{riepilogo['voto_senza_decisione']} con voto ma senza decisione")
            if questioni:
                aggiungi("attenzione", "Tabella voti",
                         "; ".join(questioni) + ".",
                         "Completa in Excel, poi 'Importa da Excel'.")
            else:
                aggiungi("ok", "Tabella voti",
                         f"{riepilogo['righe']} righe, "
                         f"{riepilogo['con_voto_docente']} con voto del docente.")
        if trascodifica.tabella_excel_piu_recente(uscita):
            aggiungi("attenzione", "Excel e tabella CSV",
                     "Excel salvato dopo il CSV: modifiche non in tabella.",
                     "Premi 'Importa da Excel' (con backup).")

    if cifrata:
        aggiungi("ok", "Mappa dei nomi", "Mappa cifrata (serve la password).")
    elif percorso_mappa.is_file():
        aggiungi("attenzione", "Mappa dei nomi",
                 "Mappa codici-nomi in chiaro, solo in locale.",
                 "Valuta 'Cifra mappa' se il PC e' condiviso.")
    else:
        aggiungi("attenzione", "Mappa dei nomi", "Mappa assente.", "Esegui il punto 1.")
    return voci


class FinestraControllo(tk.Toplevel):
    """Elenco dei controlli del lotto, con esito e cosa fare per ogni punto."""

    COLONNE = (("esito", "Esito", 84), ("controllo", "Controllo", 160),
               ("dettaglio", "Situazione", 390), ("consiglio", "Cosa fare", 280))

    def __init__(self, genitore, uscita, classe=None, proponi_voto=None, elenco=None):
        super().__init__(genitore)
        self.title("Controllo del lotto")
        self.minsize(940, 440)
        self.configure(bg=COLORI["sfondo"])
        self.transient(genitore)
        self.uscita = Path(uscita)
        self.classe = classe
        self.proponi_voto = proponi_voto
        self.elenco = elenco
        _testata_finestra(
            self, "Controllo del lotto",
            "Verifiche prima di condividere il file per l'IA e prima di chiudere il lotto",
            etichetta="Solo locale", colore_etichetta=COLORI["testo_tenue"])

        esterno = ttk.Frame(self, padding=(20, 16, 20, 16))
        esterno.pack(fill="both", expand=True)
        self.lbl_riepilogo = tk.Label(esterno, text="", bg=COLORI["sfondo"],
                                      fg=COLORI["testo"], font=FONT_BASE, anchor="w",
                                      justify="left", wraplength=820)
        self.lbl_riepilogo.pack(fill="x", pady=(0, 10))
        cornice = ttk.Frame(esterno, style="Card.TFrame")
        cornice.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(cornice, columns=tuple(c for c, _t, _l in self.COLONNE),
                                 show="headings", selectmode="browse", height=8,
                                 style="Controllo.Treeview")
        for colonna, titolo, larghezza in self.COLONNE:
            self.tree.heading(colonna, text=titolo)
            self.tree.column(colonna, width=_px_zoom(self, larghezza), anchor="w",
                             stretch=colonna in ("dettaglio", "consiglio"))
        self.tree.pack(side="left", fill="both", expand=True)
        scorri = ttk.Scrollbar(cornice, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scorri.set)
        scorri.pack(side="right", fill="y")
        self.tree.tag_configure("ok", foreground=COLORI["ok"])
        self.tree.tag_configure("attenzione", foreground=COLORI["attenzione"])
        self.tree.tag_configure("problema", foreground=COLORI["errore"])
        self.tree.tag_configure("dispari", background=COLORI["superficie_alt"])

        barra = ttk.Frame(esterno)
        barra.pack(fill="x", pady=(10, 0))
        ttk.Button(barra, text="Aggiorna", style="Secondario.TButton",
                   command=self._aggiorna).pack(side="left")
        ttk.Button(barra, text="Chiudi", style="Primario.TButton",
                   command=self.destroy).pack(side="right")
        self.bind("<Escape>", lambda _evento: self.destroy())
        self._aggiorna()
        _mano_sui_pulsanti(self)

    def _aggiorna(self):
        for elemento in self.tree.get_children():
            self.tree.delete(elemento)
        try:
            voci = dati_controllo(self.uscita, classe=self.classe, proponi_voto=self.proponi_voto,
                                  elenco=self.elenco)
        except (OSError, RuntimeError) as errore:
            voci = [{"livello": "problema", "titolo": "Controllo",
                     "dettaglio": f"Non riuscito: {errore}", "consiglio": ""}]
        problemi = attenzioni = 0
        for indice, voce in enumerate(voci):
            etichetta = LIVELLI_CONTROLLO.get(voce["livello"], "OK")
            tags = [voce["livello"]] + (["dispari"] if indice % 2 else [])
            self.tree.insert("", "end", values=(etichetta, voce["titolo"],
                                                voce["dettaglio"], voce["consiglio"]),
                             tags=tuple(tags))
            if voce["livello"] == "problema":
                problemi += 1
            elif voce["livello"] == "attenzione":
                attenzioni += 1
        if problemi:
            testo = f"{problemi} punti da sistemare prima di condividere o chiudere il lotto."
        elif attenzioni:
            testo = f"Nessun blocco: {attenzioni} punti da controllare."
        else:
            testo = "Tutto in ordine: il lotto e' pronto."
        self.lbl_riepilogo.configure(text=testo)


class FinestraCercaRevisione(tk.Toplevel):
    """Cerca un testo in tutti i testi di revisione/ e lo sostituisce in blocco."""

    COLONNE = (("codice", "Codice", 90), ("occorrenze", "Occorrenze", 100),
               ("esempio", "Prima riga trovata", 520))

    def __init__(self, genitore, uscita, al_dopo=None):
        super().__init__(genitore)
        self.title("Cerca e sostituisci nelle prove")
        self.minsize(760, 480)
        self.configure(bg=COLORI["sfondo"])
        self.transient(genitore)
        self.uscita = Path(uscita)
        self.al_dopo = al_dopo
        self._risultati = []
        self._termine_cercato = None
        _testata_finestra(
            self, "Cerca nelle prove",
            "Cerca e sostituisci in tutti i testi di revisione/ (le prove escluse restano intatte)",
            etichetta="Solo locale", colore_etichetta=COLORI["testo_tenue"])

        esterno = ttk.Frame(self, padding=(20, 16, 20, 16))
        esterno.pack(fill="both", expand=True)
        strumenti = ttk.Frame(esterno, style="Strumenti.TFrame", padding=(14, 10))
        strumenti.pack(fill="x", pady=(0, 10))
        riga1 = ttk.Frame(strumenti, style="Strumenti.TFrame")
        riga1.pack(fill="x")
        ttk.Label(riga1, text="Trova", style="EtichettaStrumenti.TLabel").pack(
            side="left", padx=(0, 8))
        self.var_trova = tk.StringVar()
        self.ent_trova = ttk.Entry(riga1, textvariable=self.var_trova, width=34)
        self.ent_trova.pack(side="left")
        self.ent_trova.bind("<Return>", lambda _evento: self._cerca())
        self.var_ignora = tk.BooleanVar(value=True)
        ttk.Checkbutton(riga1, text="Ignora maiuscole e minuscole", variable=self.var_ignora,
                        style="Strumenti.TCheckbutton").pack(side="left", padx=(12, 0))
        # Se il termine cambia, i risultati mostrati non sono piu' validi: serve "Cerca".
        self.var_trova.trace_add("write", lambda *_argomenti: self._termine_cambiato())
        riga2 = ttk.Frame(strumenti, style="Strumenti.TFrame")
        riga2.pack(fill="x", pady=(8, 0))
        ttk.Label(riga2, text="Sostituisci con", style="EtichettaStrumenti.TLabel").pack(
            side="left", padx=(0, 8))
        self.var_sostituisci = tk.StringVar()
        self.ent_sostituisci = ttk.Entry(riga2, textvariable=self.var_sostituisci, width=34)
        self.ent_sostituisci.pack(side="left")
        self.btn_cerca = ttk.Button(riga2, text="Cerca", style="Secondario.TButton",
                                    command=self._cerca)
        self.btn_cerca.pack(side="left", padx=(12, 0))
        self.btn_sostituisci = ttk.Button(riga2, text="Sostituisci in tutte le prove",
                                          style="Secondario.TButton",
                                          command=self._sostituisci, state="disabled")
        self.btn_sostituisci.pack(side="left", padx=(8, 0))

        cornice = ttk.Frame(esterno, style="Card.TFrame")
        cornice.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(cornice, columns=tuple(c for c, _t, _l in self.COLONNE),
                                 show="headings", selectmode="browse", height=6)
        for colonna, titolo, larghezza in self.COLONNE:
            self.tree.heading(colonna, text=titolo)
            self.tree.column(colonna, width=_px_zoom(self, larghezza), anchor="w")
        self.tree.pack(side="left", fill="both", expand=True)
        scorri = ttk.Scrollbar(cornice, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scorri.set)
        scorri.pack(side="right", fill="y")
        self.tree.tag_configure("dispari", background=COLORI["superficie_alt"])

        barra = ttk.Frame(esterno)
        barra.pack(fill="x", pady=(10, 0))
        self.lbl_esito = tk.Label(barra, text="Scrivi un testo e premi Cerca.", bg=COLORI["sfondo"],
                                  fg=COLORI["testo_tenue"], font=FONT_PICCOLO, anchor="w",
                                  justify="left", wraplength=520)
        self.lbl_esito.pack(side="left", fill="x", expand=True)
        ttk.Button(barra, text="Chiudi", style="Primario.TButton",
                   command=self.destroy).pack(side="right")
        self.bind("<Escape>", lambda _evento: self.destroy())
        self.ent_trova.focus_set()
        _mano_sui_pulsanti(self)

    def _mostra_risultati(self):
        for elemento in self.tree.get_children():
            self.tree.delete(elemento)
        for indice, voce in enumerate(self._risultati):
            self.tree.insert("", "end", iid=str(indice),
                             values=(voce["codice"], voce["occorrenze"], voce["esempio"]),
                             tags=("dispari",) if indice % 2 else ())

    def _termine_cambiato(self):
        """Il termine da cercare e' cambiato: disattiva la sostituzione finche' non si cerca."""
        if self.var_trova.get() == self._termine_cercato:
            return
        with contextlib.suppress(tk.TclError):
            self.btn_sostituisci.configure(state="disabled")
            if self._termine_cercato is not None:
                self.lbl_esito.configure(
                    text="Termine cambiato: premi Cerca per aggiornare i risultati.")

    def _cerca(self):
        termine = self.var_trova.get()
        self._termine_cercato = termine
        try:
            self._risultati = lotto.cerca_in_revisione(
                self.uscita, termine, bool(self.var_ignora.get()))
        except (OSError, RuntimeError) as errore:
            self._risultati = []
            self._mostra_risultati()
            self.lbl_esito.configure(text=str(errore))
            self.btn_sostituisci.configure(state="disabled")
            return self._risultati
        self._mostra_risultati()
        totale = sum(voce["occorrenze"] for voce in self._risultati)
        if not self._risultati:
            self.lbl_esito.configure(text="Nessuna occorrenza trovata nei testi in revisione/.")
        else:
            self.lbl_esito.configure(
                text=(f"{totale} occorrenze in {len(self._risultati)} file. "
                      "La sostituzione copia prima i testi in backup/."))
        self.btn_sostituisci.configure(
            state="normal" if self._risultati and self.var_trova.get().strip() else "disabled")
        return self._risultati

    def _sostituisci(self):
        termine = self.var_trova.get()
        if not termine.strip():
            return
        nuovo = self.var_sostituisci.get()
        if termine == nuovo:
            messagebox.showinfo(
                "Sostituzione in blocco",
                "Il testo da cercare e quello di sostituzione sono uguali: nessuna modifica.",
                parent=self)
            return
        if termine != self._termine_cercato or not self._risultati:
            # Ricalcola sempre per il termine attuale: i numeri del riepilogo restano veri.
            self._cerca()
        if not self._risultati:
            return
        totale = sum(voce["occorrenze"] for voce in self._risultati)
        elenco = ", ".join(voce["codice"] for voce in self._risultati[:12])
        altro = f" e altri {len(self._risultati) - 12}" if len(self._risultati) > 12 else ""
        if not messagebox.askyesno(
                "Sostituzione in blocco",
                f"Sostituire {termine!r} con {nuovo!r} in {totale} "
                f"occorrenze ({len(self._risultati)} file: {elenco}{altro})?\n\n"
                "I testi attuali vengono prima copiati in backup/. "
                "Dopo la sostituzione va rigenerato il file per l'IA (punto 2).", parent=self):
            return
        try:
            esito = lotto.sostituisci_in_revisione(
                self.uscita, termine, nuovo, bool(self.var_ignora.get()))
        except (OSError, RuntimeError) as errore:
            messagebox.showerror("Sostituzione non riuscita", str(errore), parent=self)
            return
        self._cerca()
        self.lbl_esito.configure(
            text=(f"Sostituite {esito['sostituzioni']} occorrenze in {esito['file']} file "
                  f"(copie originali in backup/). Rigenera il file per l'IA (punto 2)."))
        if self.al_dopo:
            self.al_dopo()


class FinestraScansionePrivacy(tk.Toplevel):
    """Scansione dei testi di revisione: nomi della classe, dati personali, termini extra."""

    COLONNE = (("codice", "Codice", 80), ("riga", "Riga", 55), ("tipo", "Tipo", 120),
               ("trovato", "Trovato", 170), ("testo", "Riga del testo", 330))

    def __init__(self, genitore, uscita, classe=None, elenco=None, al_apri=None):
        super().__init__(genitore)
        self.title("Scansione testi in revisione")
        self.minsize(820, 480)
        self.configure(bg=COLORI["sfondo"])
        self.transient(genitore)
        self.uscita = Path(uscita)
        self.classe = classe
        self.elenco = elenco
        self.al_apri = al_apri
        self._segnalazioni = []
        _testata_finestra(
            self, "Scansione testi in revisione",
            "Nomi della classe, dati personali e termini extra nei testi di revisione/",
            etichetta="Solo locale", colore_etichetta=COLORI["testo_tenue"])

        esterno = ttk.Frame(self, padding=(20, 16, 20, 16))
        esterno.pack(fill="both", expand=True)
        self.lbl_riepilogo = tk.Label(esterno, text="", bg=COLORI["sfondo"], fg=COLORI["testo"],
                                      font=FONT_BASE, anchor="w", justify="left",
                                      wraplength=760)
        self.lbl_riepilogo.pack(fill="x", pady=(0, 10))
        cornice = ttk.Frame(esterno, style="Card.TFrame")
        cornice.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(cornice, columns=tuple(c for c, _t, _l in self.COLONNE),
                                 show="headings", selectmode="browse", height=9,
                                 style="Controllo.Treeview")
        for colonna, titolo, larghezza in self.COLONNE:
            self.tree.heading(colonna, text=titolo)
            self.tree.column(colonna, width=_px_zoom(self, larghezza), anchor="w",
                             stretch=colonna == "testo")
        self.tree.pack(side="left", fill="both", expand=True)
        scorri = ttk.Scrollbar(cornice, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scorri.set)
        scorri.pack(side="right", fill="y")
        self.tree.tag_configure("nome", foreground=COLORI["errore"])
        self.tree.tag_configure("dato", foreground=COLORI["errore"])
        self.tree.tag_configure("termine", foreground=COLORI["attenzione"])
        self.tree.tag_configure("dispari", background=COLORI["superficie_alt"])
        self.tree.bind("<<TreeviewSelect>>", lambda _evento: self._aggiorna_pulsanti())
        self.tree.bind("<Double-1>", lambda _evento: self._apri_selezionato())
        self.tree.bind("<Return>", lambda _evento: self._apri_selezionato())

        barra = ttk.Frame(esterno)
        barra.pack(fill="x", pady=(10, 0))
        ttk.Button(barra, text="Scansiona", style="Secondario.TButton",
                   command=self._scansiona).pack(side="left")
        self.btn_apri = ttk.Button(barra, text="Apri testo selezionato",
                                   style="Secondario.TButton",
                                   command=self._apri_selezionato, state="disabled")
        self.btn_apri.pack(side="left", padx=(8, 0))
        ttk.Button(barra, text="Chiudi", style="Primario.TButton",
                   command=self.destroy).pack(side="right")
        self.lbl_esito = tk.Label(barra, text="", bg=COLORI["sfondo"], fg=COLORI["testo_tenue"],
                                  font=FONT_PICCOLO, anchor="w", justify="left",
                                  wraplength=400)
        self.lbl_esito.pack(side="left", fill="x", expand=True, padx=(12, 0))
        self.bind("<Escape>", lambda _evento: self.destroy())
        self._scansiona()
        _mano_sui_pulsanti(self)


    def _scansiona(self):
        for elemento in self.tree.get_children():
            self.tree.delete(elemento)
        try:
            esito = lotto.scansione_privacy(self.uscita, classe=self.classe, elenco=self.elenco)
        except (OSError, RuntimeError) as errore:
            self._segnalazioni = []
            self.lbl_riepilogo.configure(text=f"Scansione non riuscita: {errore}")
            self.lbl_esito.configure(text="")
            self._aggiorna_pulsanti()
            return
        self._segnalazioni = esito["segnalazioni"]
        for indice, voce in enumerate(self._segnalazioni):
            tag = ("nome" if voce["tipo"] == "nome classe"
                   else "termine" if voce["tipo"] == "termine extra" else "dato")
            tags = (tag, "dispari") if indice % 2 else (tag,)
            self.tree.insert("", "end", iid=str(indice),
                             values=(voce["codice"], voce["riga"], voce["tipo"],
                                     voce["valore"], voce["testo"]), tags=tags)
        parti = [f"{esito['testi']} testi esaminati"]
        if self.classe:
            parti.append("nomi da classe.txt")
        if self.elenco:
            parti.append("termini extra")
        self.lbl_riepilogo.configure(text=" - ".join(parti) + ".")
        if self._segnalazioni:
            codici = sorted({voce["codice"] for voce in self._segnalazioni})
            self.lbl_esito.configure(
                text=(f"{_righe_testo(len(self._segnalazioni), 'elemento', 'elementi')} in "
                      f"{_righe_testo(len(codici), 'testo', 'testi')}. "
                      "Doppio clic per aprire il testo."),
                fg=COLORI["errore"])
        else:
            self.lbl_esito.configure(
                text="Nessun nome, dato personale o termine extra trovato.", fg=COLORI["ok"])
        self._aggiorna_pulsanti()

    def _selezionata(self):
        selezione = self.tree.selection()
        if not selezione:
            return None
        indice = int(selezione[0])
        return self._segnalazioni[indice] if 0 <= indice < len(self._segnalazioni) else None

    def _aggiorna_pulsanti(self):
        with contextlib.suppress(tk.TclError):
            self.btn_apri.configure(
                state="normal" if self._selezionata() and self.al_apri else "disabled")

    def _apri_selezionato(self):
        voce = self._selezionata()
        if voce and self.al_apri:
            self.al_apri(voce["codice"])


class _Tooltip:
    """Piccolo fumetto di aiuto al passaggio del mouse (tkinter non lo offre nativo)."""

    def __init__(self, widget, testo):
        self.widget = widget
        self.testo = testo
        self.finestra = None
        self._timer = None
        widget.bind("<Enter>", self._pianifica, add="+")
        widget.bind("<Leave>", self._nascondi, add="+")
        widget.bind("<Destroy>", self._nascondi, add="+")

    def _pianifica(self, _evento=None):
        if self.finestra is not None or self._timer is not None:
            return
        try:
            self._timer = self.widget.after(350, self._mostra)
        except tk.TclError:
            self._timer = None

    def _mostra(self, _evento=None):
        self._timer = None
        if self.finestra is not None:
            return
        try:
            if not self.widget.winfo_exists():
                return
            x = self.widget.winfo_rootx() + 10
            y = self.widget.winfo_rooty() + self.widget.winfo_height() + 6
        except tk.TclError:
            return
        self.finestra = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry(f"+{x}+{y}")
        etichetta = tk.Label(tw, text=self.testo, bg=COLORI["primario_scuro"],
                             fg="#FFFFFF", font=FONT_PICCOLO, padx=10, pady=6,
                             justify="left", wraplength=280,
                             highlightthickness=1, highlightbackground=COLORI["accento"])
        etichetta.pack()

    def _nascondi(self, _evento=None):
        if self._timer is not None:
            with contextlib.suppress(tk.TclError):
                self.widget.after_cancel(self._timer)
            self._timer = None
        if self.finestra is not None:
            with contextlib.suppress(tk.TclError):
                self.finestra.destroy()
            self.finestra = None


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"Prove anonimizzate v{VERSIONE} - strumento per il docente")
        self.minsize(720, 480)

        impostazioni = self._carica_impostazioni()
        self._profilo_iniziale = impostazioni.get("profilo") or ""
        self._larghezza_compatto = int(
            impostazioni.get("larghezza_compatto") or LARGHEZZA_LAYOUT_COMPATTO)
        self._zoom_interfaccia = int(
            impostazioni.get("zoom_interfaccia") or ZOOM_INTERFACCIA_DEFAULT)
        # Zoom dell'interfaccia: si scala tk scaling (i font sono in punti) e le misure
        # in pixel delle tabelle; i valori di riferimento restano quelli a 100%.
        self._scaling_base = float(self.tk.call("tk", "scaling"))
        global _SCALING_BASE
        _SCALING_BASE = self._scaling_base
        self.tk.call("tk", "scaling",
                     self._scaling_base * self._zoom_interfaccia / 100.0)
        self.var_prove = tk.StringVar(value=impostazioni.get("prove") or _valore_iniziale(DEMO / "prove", BASE / "prove"))
        self.var_classe = tk.StringVar(value=impostazioni.get("classe") or _valore_iniziale(DEMO / "classe.txt", BASE / "classe.txt"))
        self.var_uscita = tk.StringVar(value=impostazioni.get("uscita") or _valore_iniziale(DEMO / "uscita", BASE / "uscita-classe"))
        self.var_consegna = tk.StringVar(value=impostazioni.get("consegna") or _valore_iniziale(DEMO / "consegna.txt", BASE / "consegna.txt"))
        self.var_griglia = tk.StringVar(value=impostazioni.get("griglia") or _valore_iniziale(DEMO / "griglia.txt", BASE / "griglia.txt"))
        self.var_istruzioni = tk.StringVar(value=impostazioni.get("istruzioni") or "")
        self.var_elenco = tk.StringVar(value=impostazioni.get("elenco") or "")
        self.var_conferma = tk.BooleanVar(value=False)
        self.var_proponi_voto = tk.BooleanVar(value=bool(impostazioni.get("proponi_voto", True)))
        self.var_filtro = tk.StringVar(value="")

        self._occupato = False
        self._pulsanti = []
        self._revisione_file = {}
        self._editori = {}
        self._studenti = {}
        self._timer_filtro = None
        self._ordinamento = ("codice", False)
        self._cache_mappa = (None, {})
        self._cache_voti = (None, {})
        self._cache_pulsanti_secondari = None
        self._stato_chip = None
        self._stati_correnti = {}
        self._filtro_stato = None
        self._card_frames = {}
        self._lbl_stepper = {}
        self._testi_stepper = {}
        self._stepper_fatti = {}
        self._passo_attivo = None
        self._ultimo_backup_import = None
        self._testata_compatta = False
        self._sottotitoli_card = []

        self._prepara_stile()
        self._costruisci_interfaccia()
        self._dimensiona_finestra()
        self._aggiorna_pulsanti()
        self._aggiorna_tabella()

        avvisi = getattr(self, "_avvisi_impostazioni", [])
        if avvisi:
            messagebox.showwarning(
                "Impostazioni non piu' valide",
                "Alcuni percorsi salvati non esistono piu' e sono stati reimpostati:\n\n"
                + "\n".join(avvisi))
        self._carica_risposta_precedente()
        self._aggiorna_stato_bundle()
        self._riepiloga_cartella_prove()
        _mano_sui_pulsanti(self)

    # --- impostazioni -----------------------------------------------------

    def _carica_impostazioni(self):
        self._avvisi_impostazioni = []
        try:
            testo = leggi_testo_limitato(BASE / FILE_IMPOSTAZIONI, MAX_FILE_CONFIGURAZIONE,
                                         "impostazioni")
            dati = json.loads(testo)
        except (OSError, RuntimeError, ValueError, TypeError):
            return {}
        if not isinstance(dati, dict):
            return {}
        tipi = {"prove": str, "classe": str, "uscita": str, "consegna": str,
                "griglia": str, "elenco": str, "istruzioni": str, "profilo": str,
                "proponi_voto": bool, "larghezza_compatto": int, "zoom_interfaccia": int}
        validi = {
            chiave: valore for chiave, valore in dati.items()
            if chiave in tipi and isinstance(valore, tipi[chiave])
            and not (tipi[chiave] is int and isinstance(valore, bool))
        }
        # Soglia del layout compatto: accetta solo valori sensati, altrimenti vale il predefinito.
        soglia = validi.get("larghezza_compatto")
        if isinstance(soglia, int) and not (800 <= soglia <= 4000):
            validi.pop("larghezza_compatto", None)
        zoom = validi.get("zoom_interfaccia")
        if isinstance(zoom, int) and not (ZOOM_INTERFACCIA_MIN <= zoom <= ZOOM_INTERFACCIA_MAX):
            validi.pop("zoom_interfaccia", None)
        # i percorsi salvati che non esistono piu' (cartelle spostate/rimosse) vengono scartati:
        # si torna al valore predefinito, cosi' il programma non cerca prove in posti spariti
        for chiave in ("prove", "classe", "consegna", "griglia", "istruzioni", "elenco"):
            valore = validi.get(chiave)
            if isinstance(valore, str) and valore.strip() and not _esiste(valore):
                self._avvisi_impostazioni.append(
                    f"Percorso salvato non trovato ({chiave}): {valore} - uso il valore predefinito.")
                validi.pop(chiave, None)
        uscita = validi.get("uscita")
        if isinstance(uscita, str) and uscita.strip():
            percorso_uscita = Path(uscita)
            if not _esiste(percorso_uscita) and not _esiste(percorso_uscita.parent):
                self._avvisi_impostazioni.append(
                    f"Cartella di uscita salvata non raggiungibile: {uscita} - uso la predefinita.")
                validi.pop("uscita", None)
        profilo = validi.get("profilo")
        if isinstance(profilo, str) and profilo and profilo not in profili.elenco_profili(BASE):
            validi.pop("profilo", None)
        return validi

    def _salva_impostazioni(self):
        dati = {
            "prove": self.var_prove.get(), "classe": self.var_classe.get(),
            "uscita": self.var_uscita.get(), "consegna": self.var_consegna.get(),
            "griglia": self.var_griglia.get(), "elenco": self.var_elenco.get(),
            "istruzioni": self.var_istruzioni.get(),
            "profilo": self.var_profilo.get(),
            "proponi_voto": bool(self.var_proponi_voto.get()),
            "larghezza_compatto": int(getattr(self, "_larghezza_compatto",
                                             LARGHEZZA_LAYOUT_COMPATTO)),
            "zoom_interfaccia": int(getattr(self, "_zoom_interfaccia",
                                            ZOOM_INTERFACCIA_DEFAULT)),
        }
        with contextlib.suppress(OSError):
            scrivi_testo_sicuro(BASE / FILE_IMPOSTAZIONI, json.dumps(dati, ensure_ascii=False, indent=2) + "\n")

    # --- stile ------------------------------------------------------------

    def _prepara_stile(self):
        stile = ttk.Style(self)
        with contextlib.suppress(tk.TclError):
            stile.theme_use("clam")
        self.configure(bg=COLORI["sfondo"])
        fattore = self._zoom_interfaccia / 100.0
        stile.configure(".", background=COLORI["sfondo"], foreground=COLORI["testo"],
                        font=FONT_BASE, focuscolor=COLORI["primario"])
        stile.configure("TFrame", background=COLORI["sfondo"])
        stile.configure("Card.TFrame", background=COLORI["superficie"])
        stile.configure("TLabel", background=COLORI["superficie"], foreground=COLORI["testo"])
        stile.configure("Tenue.TLabel", background=COLORI["superficie"],
                        foreground=COLORI["testo_tenue"], font=FONT_PICCOLO)
        stile.configure("Strumenti.TFrame", background=COLORI["superficie_alt"])
        stile.configure("TenueStrumenti.TLabel", background=COLORI["superficie_alt"],
                        foreground=COLORI["testo_tenue"], font=FONT_PICCOLO)
        stile.configure("EtichettaStrumenti.TLabel", background=COLORI["superficie_alt"],
                        foreground=COLORI["primario_scuro"], font=FONT_ETICHETTA)
        stile.configure("Cerca.TLabel", background=COLORI["superficie_alt"],
                        foreground=COLORI["primario"], font=FONT_PICCOLO_BOLD)
        stile.configure("TEntry", fieldbackground="#FFFFFF", foreground=COLORI["testo"],
                        bordercolor=COLORI["bordo"], lightcolor=COLORI["bordo"],
                        darkcolor=COLORI["bordo"], padding=(10, 7))
        stile.map("TEntry", bordercolor=[("focus", COLORI["primario"])],
                  lightcolor=[("focus", COLORI["primario"])],
                  darkcolor=[("focus", COLORI["primario"])],
                  fieldbackground=[("disabled", COLORI["superficie_alt"])])
        stile.configure("TCombobox", fieldbackground="#FFFFFF", background=COLORI["superficie_alt"],
                        foreground=COLORI["testo"], bordercolor=COLORI["bordo"],
                        lightcolor=COLORI["bordo"], darkcolor=COLORI["bordo"],
                        arrowcolor=COLORI["primario"], padding=(10, 6))
        stile.map("TCombobox", fieldbackground=[("readonly", "#FFFFFF")],
                  foreground=[("readonly", COLORI["testo"])],
                  bordercolor=[("focus", COLORI["primario"])],
                  selectbackground=[("readonly", "#FFFFFF")],
                  selectforeground=[("readonly", COLORI["testo"])])
        stile.configure("TCheckbutton", background=COLORI["superficie"],
                        foreground=COLORI["testo"], padding=(2, 5),
                        indicatorcolor="#FFFFFF", focuscolor=COLORI["primario"])
        stile.configure("Strumenti.TCheckbutton", background=COLORI["superficie_alt"],
                        foreground=COLORI["testo_tenue"], font=FONT_PICCOLO,
                        indicatorcolor="#FFFFFF", focuscolor=COLORI["primario"])
        stile.map("Strumenti.TCheckbutton",
                  background=[("active", COLORI["superficie_alt"])],
                  indicatorcolor=[("selected", COLORI["primario"]),
                                  ("active", COLORI["primario_soft"])])
        stile.map("TCheckbutton",
                  background=[("active", COLORI["superficie"])],
                  indicatorcolor=[("selected", COLORI["primario"]),
                                  ("active", COLORI["primario_soft"])],
                  foreground=[("disabled", COLORI["testo_tenue"])])
        stile.configure("Primario.TButton", background=COLORI["primario"], foreground="#FFFFFF",
                        padding=(20, 12), font=FONT_PULSANTE, borderwidth=0,
                        bordercolor=COLORI["primario"], lightcolor=COLORI["primario"],
                        darkcolor=COLORI["primario"], relief="flat")
        stile.map("Primario.TButton",
                  background=[("disabled", COLORI["primario_disabilitato"]),
                              ("pressed", COLORI["primario_scuro"]),
                              ("active", COLORI["primario_hover"])],
                  foreground=[("disabled", COLORI["primario_disabilitato_testo"])])
        stile.configure("Secondario.TButton", background="#FFFFFF",
                        foreground=COLORI["primario_scuro"], padding=(14, 9),
                        font=FONT_BASE, borderwidth=1, bordercolor=COLORI["bordo_forte"],
                        lightcolor=COLORI["bordo_forte"], darkcolor=COLORI["bordo_forte"],
                        relief="flat")
        stile.map("Secondario.TButton",
                  background=[("disabled", COLORI["disabilitato_sfondo"]),
                              ("pressed", COLORI["primario_soft"]),
                              ("active", COLORI["primario_soft"])],
                  bordercolor=[("disabled", COLORI["disabilitato_bordo"]),
                               ("active", COLORI["primario"])],
                  lightcolor=[("disabled", COLORI["disabilitato_bordo"]),
                              ("active", COLORI["primario"])],
                  darkcolor=[("disabled", COLORI["disabilitato_bordo"]),
                             ("active", COLORI["primario"])],
                  foreground=[("disabled", COLORI["disabilitato_testo"]),
                              ("active", COLORI["primario"])])
        stile.configure("Strumento.TButton", background=COLORI["superficie_alt"],
                        foreground=COLORI["primario_scuro"], padding=(11, 7),
                        font=FONT_PICCOLO_BOLD, borderwidth=1, bordercolor=COLORI["bordo"],
                        lightcolor=COLORI["bordo"], darkcolor=COLORI["bordo"], relief="flat")
        stile.map("Strumento.TButton",
                  background=[("pressed", COLORI["primario_soft"]),
                              ("active", "#FFFFFF")],
                  bordercolor=[("active", COLORI["primario"])],
                  lightcolor=[("active", COLORI["primario"])],
                  darkcolor=[("active", COLORI["primario"])],
                  foreground=[("active", COLORI["primario"])])
        stile.configure("Pericolo.TButton", background=COLORI["errore_sfondo"],
                        foreground=COLORI["errore"], padding=(14, 9), font=FONT_BASE,
                        borderwidth=1, bordercolor=COLORI["errore_bordo"],
                        lightcolor=COLORI["errore_bordo"],
                        darkcolor=COLORI["errore_bordo"], relief="flat")
        stile.map("Pericolo.TButton",
                  background=[("disabled", COLORI["disabilitato_sfondo"]),
                              ("pressed", COLORI["errore_hover"]),
                              ("active", COLORI["errore_hover"])],
                  bordercolor=[("disabled", COLORI["disabilitato_bordo"])],
                  foreground=[("disabled", COLORI["disabilitato_testo"])])
        stile.configure("Sottile.Horizontal.TProgressbar",
                        troughcolor=COLORI["progressione_fondo"],
                        background=COLORI["accento"], bordercolor=COLORI["progressione_fondo"],
                        lightcolor=COLORI["accento"], darkcolor=COLORI["accento"],
                        thickness=10)
        stile.configure("Vertical.TScrollbar", background=COLORI["bordo_forte"],
                        troughcolor=COLORI["sfondo"], width=12, arrowsize=13,
                        bordercolor=COLORI["sfondo"], arrowcolor=COLORI["testo_tenue"],
                        lightcolor=COLORI["bordo_forte"], darkcolor=COLORI["bordo_forte"])
        stile.map("Vertical.TScrollbar",
                  background=[("active", COLORI["primario"]),
                              ("pressed", COLORI["primario_hover"])])
        stile.configure("Treeview", background="#FFFFFF", fieldbackground="#FFFFFF",
                        foreground=COLORI["testo"], rowheight=max(30, round(44 * fattore)),
                        bordercolor=COLORI["bordo"], font=FONT_BASE, borderwidth=0)
        stile.configure("Controllo.Treeview", background="#FFFFFF", fieldbackground="#FFFFFF",
                        foreground=COLORI["testo"], rowheight=max(24, round(34 * fattore)),
                        bordercolor=COLORI["bordo"], font=FONT_PICCOLO, borderwidth=0)
        stile.map("Controllo.Treeview",
                  background=[("selected", COLORI["selezione"])],
                  foreground=[("selected", COLORI["testo"])])
        stile.configure("Treeview.Heading", background=COLORI["superficie_testa"],
                        foreground=COLORI["primario_scuro"], font=FONT_PICCOLO_BOLD,
                        relief="flat", padding=(12, 12), borderwidth=0)
        stile.map("Treeview.Heading", background=[("active", COLORI["primario_soft"])])
        stile.map("Treeview", background=[("selected", COLORI["selezione"])],
                  foreground=[("selected", COLORI["testo"])])

    def _intestazione(self):
        testata = tk.Frame(self, bg=COLORI["primario_scuro"])
        testata.grid(row=0, column=0, sticky="ew")
        testata.columnconfigure(1, weight=1)
        marchio = tk.Canvas(testata, width=54, height=54, bg=COLORI["primario_scuro"],
                            highlightthickness=0, bd=0)
        marchio.grid(row=0, column=0, padx=(22, 15), pady=15)
        marchio.create_polygon(12, 3, 42, 3, 51, 12, 51, 42, 42, 51, 12, 51, 3, 42, 3, 12,
                               fill=COLORI["accento"], outline=COLORI["testata_accento"], width=2,
                               smooth=True, splinesteps=12)
        marchio.create_text(27, 27, text="PA", fill=COLORI["primario_scuro"],
                            font=FONT_BADGE)
        titolo = tk.Frame(testata, bg=COLORI["primario_scuro"])
        titolo.grid(row=0, column=1, sticky="w", pady=14)
        riga_titolo = tk.Frame(titolo, bg=COLORI["primario_scuro"])
        riga_titolo.pack(anchor="w")
        self.lbl_titolo_prove = tk.Label(riga_titolo, text="Prove", bg=COLORI["primario_scuro"],
                                         fg="#FFFFFF", font=FONT_TITOLO)
        self.lbl_titolo_prove.pack(side="left")
        self.lbl_titolo_anonimizzate = tk.Label(riga_titolo, text=" anonimizzate",
                                                bg=COLORI["primario_scuro"],
                                                fg=COLORI["testata_accento"], font=FONT_TITOLO)
        self.lbl_titolo_anonimizzate.pack(side="left")
        tk.Label(riga_titolo, text=f"v{VERSIONE}", bg=COLORI["testata_pillola"],
                 fg=COLORI["testata_accento"],
                 font=FONT_CHIP, padx=10, pady=3, highlightthickness=1,
                 highlightbackground=COLORI["testata_bordo"]).pack(side="left", padx=(12, 0))
        self.lbl_sottotitolo_testata = tk.Label(
            titolo, text="Anonimizza in locale, rivedi le prove, prepara il file per l'IA e la tabella dei voti.",
            bg=COLORI["primario_scuro"], fg=COLORI["testata_testo"], font=FONT_PICCOLO)
        self.lbl_sottotitolo_testata.pack(anchor="w", pady=(3, 0))
        self.chip_ocr = tk.Label(testata, text="", font=FONT_CHIP, padx=12, pady=6,
                                 fg="#FFFFFF", cursor="hand2", bd=0, highlightthickness=1,
                                 highlightbackground=COLORI["testata_bordo"],
                                 highlightcolor=COLORI["testata_accento"])
        self.chip_ocr.grid(row=0, column=2, padx=(0, 6), pady=15)
        self.chip_ocr.bind("<Button-1>", self._mostra_guida_strumenti)
        _rendi_cliccabile(self.chip_ocr, self._mostra_guida_strumenti)
        _Tooltip(self.chip_ocr, "Clicca: stato e installazione di OCR e PDF")
        self.chip_pdf = tk.Label(testata, text="", font=FONT_CHIP, padx=12, pady=6,
                                 fg="#FFFFFF", cursor="hand2", bd=0, highlightthickness=1,
                                 highlightbackground=COLORI["testata_bordo"],
                                 highlightcolor=COLORI["testata_accento"])
        self.chip_pdf.grid(row=0, column=3, padx=(0, 8), pady=15)
        self.chip_pdf.bind("<Button-1>", self._mostra_guida_strumenti)
        _rendi_cliccabile(self.chip_pdf, self._mostra_guida_strumenti)
        _Tooltip(self.chip_pdf, "Clicca: stato e installazione di OCR e PDF")
        tk.Button(testata, text="?", command=self._mostra_aiuto, font=FONT_PULSANTE,
                  bg=COLORI["testata_pillola"], fg="#FFFFFF",
                  activebackground=COLORI["primario"],
                  activeforeground="#FFFFFF", relief="flat", bd=0, width=3,
                  cursor="hand2", highlightthickness=1,
                  highlightbackground=COLORI["testata_bordo"]).grid(
            row=0, column=4, padx=(0, 22), pady=15)
        striscia = tk.Canvas(testata, height=4, bg=COLORI["accento"],
                             highlightthickness=0, bd=0)
        striscia.grid(row=1, column=0, columnspan=5, sticky="ew")
        striscia.bind("<Configure>", lambda _evento, c=striscia: _disegna_gradiente(c))
        self._crea_stepper(testata)
        self._aggiorna_chip()

    def _crea_stepper(self, testata):
        """Barra di avanzamento: mostra quali file esistono e porta alla sezione con un clic."""
        fascia = tk.Frame(testata, bg=COLORI["stepper"])
        fascia.grid(row=2, column=0, columnspan=5, sticky="ew")
        voci = (("percorsi", "Percorsi"), ("passo1", "1 Anonimizza"),
                ("passo2", "2 File per l'IA"), ("passo3", "3 Tabella"))
        tk.Frame(fascia, bg=COLORI["stepper"], width=12).pack(side="left")
        for posizione, (chiave, testo) in enumerate(voci):
            if posizione:
                tk.Label(fascia, text="\u203a", bg=COLORI["stepper"], fg=COLORI["stepper_sep"],
                         font=FONT_STEPPER).pack(side="left", padx=1)
            etichetta = tk.Label(fascia, text=testo, bg=COLORI["stepper"],
                                 fg=COLORI["stepper_testo"], font=FONT_STEPPER,
                                 padx=13, pady=8, cursor="hand2", highlightthickness=1,
                                 highlightbackground=COLORI["stepper"],
                                 highlightcolor=COLORI["accento"])
            etichetta.pack(side="left")
            etichetta.bind("<Button-1>", lambda _evento, k=chiave: self._vai_al_passo(k))
            _rendi_cliccabile(etichetta, lambda k=chiave: self._vai_al_passo(k))
            etichetta.bind("<Enter>", lambda evento: evento.widget.configure(
                fg="#FFFFFF", bg=COLORI["stepper_hover"]))
            etichetta.bind("<Leave>", lambda _evento, k=chiave: self._colora_stepper(k))
            self._lbl_stepper[chiave] = etichetta
            self._testi_stepper[chiave] = testo

    def _colora_stepper(self, chiave):
        etichetta = self._lbl_stepper.get(chiave)
        if etichetta is None:
            return
        # Usa lo stato calcolato dall'ultimo aggiornamento: nessun accesso al disco a ogni passaggio.
        if chiave == "percorsi":
            colore = COLORI["stepper_testo"]
        elif self._stepper_fatti.get(chiave):
            colore = COLORI["stepper_fatto"]
        else:
            colore = COLORI["stepper_testo"]
        attivo = self._passo_attivo == chiave
        etichetta.configure(fg=colore,
                            bg=COLORI["primario"] if attivo else COLORI["stepper"])

    def _aggiorna_stepper(self):
        if not self._lbl_stepper:
            return
        uscita = self._uscita()
        fatti = {"passo1": (uscita / lotto.FILE_MAPPA).exists(),
                 "passo2": self._bundle().exists(), "passo3": self._tabella().exists()}
        self._stepper_fatti = fatti
        for chiave, etichetta in self._lbl_stepper.items():
            testo = self._testi_stepper[chiave]
            if chiave == "percorsi":
                finale, colore = testo, COLORI["stepper_testo"]
            elif fatti.get(chiave):
                finale, colore = "\u2713 " + testo, COLORI["stepper_fatto"]
            else:
                finale, colore = "\u25cb " + testo, COLORI["stepper_testo"]
            sfondo = COLORI["primario"] if self._passo_attivo == chiave else COLORI["stepper"]
            etichetta.configure(text=finale, fg=colore, bg=sfondo)

    def _vai_al_passo(self, chiave):
        """Porta la finestra sulla card scelta (Percorsi o passo 1/2/3)."""
        cornice = self._card_frames.get(chiave)
        if cornice is None:
            return
        self._passo_attivo = chiave
        for nome, etichetta in self._lbl_stepper.items():
            etichetta.configure(
                bg=COLORI["primario"] if nome == chiave else COLORI["stepper"])
        for nome, cornice_card in self._card_frames.items():
            with contextlib.suppress(tk.TclError):
                cornice_card.configure(
                    highlightbackground=COLORI["primario"] if nome == chiave else COLORI["bordo"])
        self.update_idletasks()
        regione = self.tela.bbox("all")
        if not regione:
            return
        altezza = max(1, regione[3] - regione[1])
        self.tela.yview_moveto(min(1.0, max(0.0, (cornice.winfo_y() - 10) / altezza)))

    def _mostra_aiuto(self):
        messagebox.showinfo(
            "Come si usa",
            "1) Controlla i percorsi (gia' pronti per la demo).\n"
            "2) Premi '1) Anonimizza le prove', poi apri e correggi i testi in revisione/\n"
            "   (doppio clic sulla riga; Ctrl+S salva, Ctrl+F cerca nell'editor).\n"
            "3) Spunta la conferma e premi '2) Crea il file per l'agente IA': aprilo o\n"
            "   copialo e incollalo nella chat IA.\n"
            "4) Incolla la risposta dell'IA nel riquadro e premi '3) Crea la tabella finale'.\n"
            "   Con 'Salva risposta' la conservi in risposta_agente.txt; 'Anteprima tabella'\n"
            "   mostra la tabella senza aprire Excel.\n"
            "5) Apri con Excel e compila voto_docente, decisione_docente, note_docente,\n"
            "   poi premi 'Importa da Excel' per riportarli in tabella.\n\n"
            "Nell'editor: Ctrl+Z annulla, Ctrl+Y ripete, Ctrl+S salva.\n"
            "Scorciatoie: F1 guida, F5 aggiorna, Ctrl+1/2/3/0 sezioni, Ctrl+F filtro,\n"
            "Ctrl+Shift+T statistiche, Ctrl+Shift+B backup, Ctrl+Shift+V verifica file IA,\n"
            "Ctrl+Shift+K controllo del lotto, Ctrl+Shift+I importa modifiche da Excel\n"
            "   (annullabili dal menu File).\n"
            "Zoom interfaccia: Ctrl+piu'/Ctrl+meno, Ctrl+Shift+0 per 100% (menu Vista).\n"
            "Clic sulla barra in alto per andare a una sezione; tasto destro su un percorso\n"
            "per copiarlo o aprire la sua cartella.\n"
            "Clic sugli indicatori Pronte/Da controllare/Escluse per filtrare l'elenco.\n"
            "Con 'Cerca nelle prove' trovi e sostituisci un testo in tutti i file di revisione/.\n"
            "Con 'Scansiona privacy' cerchi nomi, dati personali e termini extra nei testi.\n"
            "Solo DA_CONDIVIDERE_con_agente.md va all'IA: tutto il resto resta in locale.\n"
            "Clicca gli indicatori OCR/PDF in alto per sapere cosa serve.", parent=self)

    def _mostra_guida_strumenti(self, _evento=None):
        """Spiega stato e installazione degli strumenti OCR/PDF (indicatori cliccabili)."""
        strumenti = estrai_testo.strumenti_disponibili()
        stato_ocr = "disponibile" if strumenti["ocr"] else "non trovato"
        stato_pdf = "disponibile" if strumenti["pdf"] else "non trovato"
        messagebox.showinfo(
            "Strumenti OCR e PDF",
            f"OCR immagini (Tesseract): {stato_ocr}\n"
            f"PDF (Poppler per l'OCR delle pagine): {stato_pdf}\n\n"
            "I PDF con testo vengono sempre letti: con Poppler se installato, altrimenti\n"
            "con il lettore PDF interno. Poppler serve per i PDF scansionati da OCR-izzare;\n"
            "senza, vengono segnalati nel rapporto di revisione senza bloccare il resto\n"
            "del lotto. Senza OCR funzionano i file .txt, .docx, .odt e i PDF con testo.\n\n"
            "Windows: installa Tesseract (UB Mannheim) e Poppler for Windows.\n"
            "Linux: sudo apt install tesseract-ocr tesseract-ocr-ita poppler-utils\n"
            "macOS: brew install tesseract tesseract-lang poppler\n\n"
            "Dettagli in Guida -> Diagnostica.", parent=self)

    def _barra_menu(self):
        opzioni_menu = {"tearoff": 0, "bd": 0, "relief": "flat",
                        "bg": COLORI["superficie"], "fg": COLORI["testo"],
                        "activebackground": COLORI["primario_soft"],
                        "activeforeground": COLORI["primario_scuro"],
                        "selectcolor": COLORI["primario"]}
        barra = tk.Menu(self, **opzioni_menu)
        menu_file = tk.Menu(barra, **opzioni_menu)
        menu_file.add_command(label="Aggiorna elenco (F5)", command=self._aggiorna_tutto)
        menu_file.add_separator()
        menu_file.add_command(label="Apri cartella di uscita",
                              command=lambda: self._apri(self._uscita()))
        menu_file.add_command(label="Apri cartella revisione",
                              command=lambda: self._apri(self._uscita() / CARTELLA_REVISIONE))
        menu_file.add_command(label="Apri cartella feedback",
                              command=lambda: self._apri(self._uscita() / CARTELLA_FEEDBACK))
        menu_file.add_command(label="Apri cartella backup",
                              command=lambda: self._apri(self._uscita() / CARTELLA_BACKUP))
        menu_file.add_command(label="Ripristina da backup...",
                              command=self._ripristina_backup_tabella)
        menu_file.add_command(label="Importa modifiche da Excel...",
                              command=self._importa_da_excel)
        menu_file.add_command(label="Annulla ultima importazione da Excel",
                              command=self._annulla_importazione)
        menu_file.add_command(label="Cerca e sostituisci nelle prove...",
                              command=self._cerca_nelle_prove)
        menu_file.add_command(label="Scansiona i testi in revisione...",
                              command=self._scansiona_revisione)
        menu_file.add_command(label="Controllo del lotto...",
                              command=self._mostra_controllo)
        menu_file.add_command(label="Esporta registro voti...",
                              command=self._esporta_registro_voti)
        menu_file.add_command(label="Statistiche del lotto...",
                              command=self._mostra_statistiche)
        menu_file.add_command(label="Verifica file per l'IA...",
                              command=self._verifica_bundle)
        menu_file.add_command(label="Apri cartella profili",
                              command=lambda: self._apri(BASE / profili.CARTELLA_PROFILI))
        menu_file.add_separator()
        menu_file.add_command(label="Svuota lotto...", command=self._nuovo_lotto)
        menu_file.add_separator()
        menu_file.add_command(label="Esci", command=self._chiudi)
        barra.add_cascade(label="File", menu=menu_file)
        menu_vista = tk.Menu(barra, **opzioni_menu)
        menu_vista.add_command(
            label="Ingrandisci interfaccia (Ctrl++)",
            command=lambda: self._cambia_zoom_interfaccia(PASSO_ZOOM_INTERFACCIA))
        menu_vista.add_command(
            label="Riduci interfaccia (Ctrl+-)",
            command=lambda: self._cambia_zoom_interfaccia(-PASSO_ZOOM_INTERFACCIA))
        menu_vista.add_command(
            label="Dimensioni normali (Ctrl+Shift+0)",
            command=lambda: self._cambia_zoom_interfaccia(0))
        barra.add_cascade(label="Vista", menu=menu_vista)
        menu_guida = tk.Menu(barra, **opzioni_menu)
        menu_guida.add_command(label="Come si usa", command=self._mostra_aiuto)
        menu_guida.add_command(label="Guida rapida (file)",
                               command=lambda: self._apri(BASE / "GUIDA_RAPIDA.md"))
        menu_guida.add_command(label="Strumenti OCR e PDF", command=self._mostra_guida_strumenti)
        menu_guida.add_command(label="Diagnostica", command=self._mostra_diagnostica)
        menu_guida.add_command(label="Informazioni", command=self._mostra_informazioni)
        barra.add_cascade(label="Guida", menu=menu_guida)
        self.configure(menu=barra)

    def _aggiorna_tutto(self):
        """F5: rilegge gli strumenti e ricarica l'elenco delle prove (mappa riletta da disco)."""
        self._cache_mappa = (None, {})
        self._cache_voti = (None, {})
        estrai_testo.ricontrolla_strumenti()
        self._aggiorna_chip()
        self._aggiorna_tabella()
        self._aggiorna_stato_bundle()
        self._riepiloga_tabella()

    def _riepiloga_tabella(self):
        """Dice quante righe della tabella hanno gia' il voto del docente compilato."""
        tabella = self._tabella()
        if not tabella.exists():
            self._aggiorna_hint_excel()
            return
        try:
            righe = leggi_righe_csv(tabella)
        except (OSError, RuntimeError, csv.Error):
            self._aggiorna_hint_excel()
            return
        riepilogo = trascodifica.riepilogo_tabella(righe)
        testo = (f"Tabella: {riepilogo['righe']} righe, "
                 f"{riepilogo['con_voto_docente']} con voto del docente compilato.")
        extra = []
        if riepilogo["con_decisione"]:
            extra.append(f"{riepilogo['con_decisione']} con decisione")
        if riepilogo["con_note"]:
            extra.append(f"{riepilogo['con_note']} con note")
        if riepilogo["con_feedback"]:
            extra.append(f"{riepilogo['con_feedback']} con feedback")
        if riepilogo["decisione_senza_voto"]:
            extra.append(f"{riepilogo['decisione_senza_voto']} con decisione ma senza voto")
        if riepilogo["voto_senza_decisione"]:
            extra.append(f"{riepilogo['voto_senza_decisione']} con voto ma senza decisione")
        if riepilogo["voti_docente_non_validi"]:
            extra.append(f"{riepilogo['voti_docente_non_validi']} voti non numerici")
        if extra:
            testo += " - " + ", ".join(extra) + "."
        self._stato(testo)
        self._aggiorna_hint_excel()

    def _aggiorna_hint_excel(self):
        """Segnala nella card 3 che l'Excel e' stato salvato dopo la tabella CSV."""
        with contextlib.suppress(tk.TclError):
            if trascodifica.tabella_excel_piu_recente(self._uscita()):
                self.lbl_esito.configure(text=HINT_EXCEL)
            elif self.lbl_esito.cget("text") == HINT_EXCEL:
                self.lbl_esito.configure(text="")

    @staticmethod
    def _bundle_contiene_voto(bundle):
        """True/False se il file per l'IA chiede la proposta di voto; None se il file manca."""
        return bundle_chiede_voto(bundle)

    def _aggiorna_stato_bundle(self):
        """Mostra se il file per l'IA esiste, se include la proposta di voto e se e' allineato."""
        da_rigenerare = False
        ha_voto = self._bundle_contiene_voto(self._bundle())
        if ha_voto is None:
            testo = "File per l'IA: non ancora creato (premi il pulsante 2)"
        else:
            if ha_voto:
                testo = "File per l'IA pronto: include la proposta di voto"
            else:
                testo = "File per l'IA pronto: SENZA proposta di voto"
            if ha_voto != bool(self.var_proponi_voto.get()):
                da_rigenerare = True
                testo += " - da rigenerare (premi 2)"
        self.lbl_bundle.configure(
            text=testo, foreground=COLORI["attenzione"] if da_rigenerare else COLORI["testo_tenue"])
        self._aggiorna_stepper()

    def _proponi_voto_cambiato(self):
        self._aggiorna_stato_bundle()
        if self._bundle().exists():
            self._stato("Promemoria: premi '2) Crea il file per l'agente IA' per aggiornare il file.")

    def _mostra_diagnostica(self):
        """Riepilogo di versioni, strumenti, percorsi e stato: da copiare per una segnalazione."""
        strumenti = estrai_testo.strumenti_disponibili()
        versioni = estrai_testo.versioni_strumenti()
        uscita = self._uscita()
        revisione = uscita / CARTELLA_REVISIONE
        testi_revisione = (len([p for p in revisione.glob("*.txt")
                                if p.name != "testo_originale.txt"])
                           if revisione.is_dir() else 0)
        righe = [
            f"Prove anonimizzate v{VERSIONE}",
            f"Python {sys.version.split()[0]} - tkinter {tk.TkVersion}",
            f"Sistema: {platform.platform()}",
            "",
            "Strumenti:",
            "- OCR immagini (Tesseract): "
            + (f"ok - {versioni.get('tesseract', 'presente')}" if strumenti["ocr"] else "non trovato"),
            "- PDF (Poppler): "
            + (f"ok - {versioni.get('pdftotext', 'presente')}" if strumenti["pdf"] else "non trovato"),
            "",
            "Percorsi correnti:",
            f"- prove: {self.var_prove.get()}",
            f"- classe: {self.var_classe.get()}",
            f"- uscita: {uscita}",
            f"- consegna: {self.var_consegna.get()}",
            f"- griglia: {self.var_griglia.get()}",
            f"- istruzioni: {self.var_istruzioni.get()}",
            f"- profilo: {self.var_profilo.get()}",
            "",
            "Stato della cartella di uscita:",
            f"- testi in revisione/: {testi_revisione}",
            f"- file per l'IA: {'presente' if self._bundle().exists() else 'assente'}",
            f"- tabella: {'presente' if self._tabella().exists() else 'assente'}",
            "",
            "Repository: https://github.com/riefolog-cyber/anonimizzazione-prove-scolastiche",
        ]
        AnteprimaTesto(self, titolo="Diagnostica", nome="diagnostica.txt",
                       contenuto="\n".join(righe))

    def _mostra_informazioni(self):
        messagebox.showinfo(
            "Informazioni",
            f"Prove anonimizzate v{VERSIONE}\n\n"
            "Prototipo locale per l'anonimizzazione delle prove scolastiche.\n"
            "Nessun dato esce dal computer tranne il file per l'agente IA.\n\n"
            "Repository: https://github.com/riefolog-cyber/anonimizzazione-prove-scolastiche")

    def _aggiorna_chip(self):
        strumenti = estrai_testo.strumenti_disponibili()
        compatta = self._testata_compatta
        stato = (strumenti["ocr"], strumenti["pdf"], compatta)
        if stato == self._stato_chip:
            return
        self._stato_chip = stato
        for etichetta, widget, disponibile in (
            ("OCR immagini", self.chip_ocr, strumenti["ocr"]),
            ("PDF", self.chip_pdf, strumenti["pdf"]),
        ):
            simbolo = "●" if disponibile else "○"
            if compatta:
                testo = f"{simbolo} {etichetta.split()[0]} {'ok' if disponibile else 'no'}"
            else:
                testo = f"{simbolo} {etichetta}: {'ok' if disponibile else 'non disponibile'}"
            widget.configure(
                text=testo,
                bg=COLORI["testata_pillola"],
                fg=COLORI["ok_bordo"] if disponibile else COLORI["attenzione_bordo"],
                highlightbackground=COLORI["testata_bordo"])

    def _adatta_layout(self, evento):
        """Layout compatto sotto 900 px: testata ridotta, sottotitoli nascosti, barra breve."""
        if evento.widget is not self:
            return
        # La soglia si puo' cambiare in impostazioni_gui.json (voce "larghezza_compatto").
        compatta = evento.width < self._larghezza_compatto
        if compatta == self._testata_compatta:
            return
        self._testata_compatta = compatta
        if hasattr(self, "lbl_sottotitolo_testata"):
            if compatta:
                self.lbl_sottotitolo_testata.pack_forget()
            else:
                self.lbl_sottotitolo_testata.pack(anchor="w", pady=(3, 0))
            for etichetta in (self.lbl_titolo_prove, self.lbl_titolo_anonimizzate):
                etichetta.configure(font=("Segoe UI Semibold", 19) if compatta else FONT_TITOLO)
        for etichetta in self._sottotitoli_card:
            with contextlib.suppress(tk.TclError):
                if compatta:
                    etichetta.grid_remove()
                else:
                    etichetta.grid()
        if hasattr(self, "lbl_riservatezza"):
            with contextlib.suppress(tk.TclError):
                self.lbl_riservatezza.configure(
                    text="Solo locale" if compatta else TESTO_RISERVATEZZA)
        self._adatta_scorrimento_elenco()
        self._aggiorna_chip()

    def _adatta_scorrimento_elenco(self, evento=None):
        """Mostra la barra orizzontale dell'elenco quando le colonne non entrano nella finestra."""
        if not hasattr(self, "scorri_elenco_orizzontale"):
            return
        try:
            larghezza = evento.width if evento is not None else self.tree.winfo_width()
            totale = sum(_px_zoom(self, colonna_larghezza)
                         for _colonna, _titolo, colonna_larghezza in COLONNE_ELENCO)
        except tk.TclError:
            return
        with contextlib.suppress(tk.TclError):
            if totale > larghezza:
                self.scorri_elenco_orizzontale.grid()
            else:
                self.scorri_elenco_orizzontale.grid_remove()

    def _cambia_zoom_interfaccia(self, passo=0):
        """Ctrl+piu'/Ctrl+meno/Ctrl+Shift+0: ingrandisce, riduce o ripristina l'interfaccia."""
        if passo == 0:
            nuovo = ZOOM_INTERFACCIA_DEFAULT
        else:
            nuovo = self._zoom_interfaccia + passo
        nuovo = max(ZOOM_INTERFACCIA_MIN, min(ZOOM_INTERFACCIA_MAX, nuovo))
        if nuovo == self._zoom_interfaccia:
            return
        self._zoom_interfaccia = nuovo
        self._applica_zoom_interfaccia()
        self._salva_impostazioni()
        self._stato(f"Zoom interfaccia: {nuovo}% (Ctrl+piu'/meno; Ctrl+Shift+0 per 100%).")

    def _applica_zoom_interfaccia(self):
        """Applica lo zoom: scala i caratteri (tk scaling) e le altezze/colonne delle tabelle."""
        fattore = self._zoom_interfaccia / 100.0
        with contextlib.suppress(tk.TclError):
            self.tk.call("tk", "scaling", self._scaling_base * fattore)
            stile = ttk.Style(self)
            stile.configure("Treeview", rowheight=max(30, round(44 * fattore)))
            stile.configure("Controllo.Treeview", rowheight=max(24, round(34 * fattore)))
            if hasattr(self, "tree"):
                for colonna, _titolo, larghezza in COLONNE_ELENCO:
                    self.tree.column(colonna, width=_px_zoom(self, larghezza),
                                     minwidth=_px_zoom(self, larghezza))
            self.update_idletasks()
            self._adatta_scorrimento_elenco()

    def _costruisci_interfaccia(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)
        self._barra_menu()
        self.bind("<F5>", lambda _evento: self._aggiorna_tutto())
        self.bind("<F1>", lambda _evento: self._mostra_aiuto())
        self.bind("<Control-f>", self._vai_al_filtro)
        self.bind("<Control-Shift-T>", lambda _evento: self._mostra_statistiche())
        self.bind("<Control-Shift-B>", lambda _evento: self._ripristina_backup_tabella())
        self.bind("<Control-Shift-V>", lambda _evento: self._verifica_bundle())
        self.bind("<Control-Shift-K>", lambda _evento: self._mostra_controllo())
        self.bind("<Control-Shift-I>", lambda _evento: self._importa_da_excel())
        self.bind("<Control-plus>", lambda _evento: self._cambia_zoom_interfaccia(
            PASSO_ZOOM_INTERFACCIA))
        self.bind("<Control-equal>", lambda _evento: self._cambia_zoom_interfaccia(
            PASSO_ZOOM_INTERFACCIA))
        self.bind("<Control-minus>", lambda _evento: self._cambia_zoom_interfaccia(
            -PASSO_ZOOM_INTERFACCIA))
        self.bind("<Control-Shift-0>", lambda _evento: self._cambia_zoom_interfaccia(0))
        self.bind("<Control-1>", lambda _evento: self._vai_al_passo("passo1"))
        self.bind("<Control-2>", lambda _evento: self._vai_al_passo("passo2"))
        self.bind("<Control-3>", lambda _evento: self._vai_al_passo("passo3"))
        self.bind("<Control-0>", lambda _evento: self._vai_al_passo("percorsi"))
        self._intestazione()

        esterno = ttk.Frame(self)
        esterno.grid(row=1, column=0, sticky="nsew")
        esterno.columnconfigure(0, weight=1)
        esterno.rowconfigure(0, weight=1)
        self.tela = tk.Canvas(esterno, bg=COLORI["sfondo"], highlightthickness=0, bd=0)
        self.tela.grid(row=0, column=0, sticky="nsew")
        barra_scorrimento = ttk.Scrollbar(esterno, orient="vertical", command=self.tela.yview)
        barra_scorrimento.grid(row=0, column=1, sticky="ns")
        self.tela.configure(yscrollcommand=barra_scorrimento.set)

        contenitore = ttk.Frame(self.tela, padding=(20, 16, 20, 8))
        finestra = self.tela.create_window((0, 0), window=contenitore, anchor="nw")
        contenitore.bind("<Configure>",
                         lambda _evento: self.tela.configure(scrollregion=self.tela.bbox("all")))

        def adatta_larghezza(evento):
            richiesta = contenitore.winfo_reqheight()
            self.tela.itemconfigure(finestra, width=evento.width,
                                    height=max(evento.height, richiesta))

        self.tela.bind("<Configure>", adatta_larghezza)
        self.tela.bind_all("<MouseWheel>", self._rotella_mouse)

        contenitore.columnconfigure(0, weight=1)
        self._card_percorsi(contenitore)
        self._card_passo1(contenitore)
        self._card_passo2(contenitore)
        self._card_passo3(contenitore)
        self._barra_stato()
        self._pulsanti = [self.btn1, self.btn2, self.btn3]
        self.protocol("WM_DELETE_WINDOW", self._chiudi)
        self.bind("<Configure>", self._adatta_layout, add="+")

    def _dimensiona_finestra(self):
        """Adatta la finestra allo schermo (anche con zoom/DPI alti) e la centra."""
        self.update_idletasks()
        schermo_l = max(640, self.winfo_screenwidth())
        schermo_a = max(480, self.winfo_screenheight())
        # valgono i limiti massimi; con schermi piccoli si usa tutto lo spazio disponibile
        larghezza = min(1120, schermo_l - 60)
        altezza = min(900, schermo_a - 110)
        x = max(0, (schermo_l - larghezza) // 2)
        y = max(0, (schermo_a - altezza) // 2 - 10)
        self.geometry(f"{int(larghezza)}x{int(altezza)}+{int(x)}+{int(y)}")

    def _rotella_mouse(self, evento):
        """Rotella del mouse: scorre il contenuto solo se non entra tutto in finestra."""
        try:
            if evento.widget.winfo_class() in ("Text", "Treeview", "Listbox", "TCombobox"):
                return
            if evento.widget.winfo_toplevel() is not self:
                return
        except tk.TclError:
            return
        regione = self.tela.bbox("all")
        if not regione or regione[3] - regione[1] <= self.tela.winfo_height():
            return
        passi = int(-evento.delta / 120)
        if not passi and evento.delta:
            # rotelle ad alta precisione: passo minimo di una riga
            passi = -1 if evento.delta > 0 else 1
        if passi:
            self.tela.yview_scroll(passi * 3, "units")

    def _crea_card(self, genitore, riga, titolo, numero=None, sottotitolo=None, chiave=None):
        """Card con bordo, striscia di accento e badge; restituisce (testa, corpo)."""
        cornice = tk.Frame(genitore, bg=COLORI["superficie"], highlightthickness=1,
                           highlightbackground=COLORI["bordo"], bd=0)
        cornice.grid(row=riga, column=0, sticky="ew", pady=(0, 20))
        cornice.columnconfigure(0, weight=1)
        if chiave:
            self._card_frames[chiave] = cornice
        tk.Frame(cornice, bg=COLORI["primario"] if numero else COLORI["accento"],
                 height=4).grid(row=0, column=0, sticky="ew")
        fascia = tk.Frame(cornice, bg=COLORI["superficie"])
        fascia.grid(row=1, column=0, sticky="ew")
        fascia.columnconfigure(0, weight=1)
        testa = tk.Frame(fascia, bg=COLORI["superficie"])
        testa.grid(row=0, column=0, sticky="ew", padx=(22, 22), pady=(16, 14))
        testa.columnconfigure(1, weight=1)
        if numero:
            badge = tk.Canvas(testa, width=38, height=38, bg=COLORI["superficie"],
                              highlightthickness=0, bd=0)
            badge.create_oval(1, 1, 37, 37, fill=COLORI["primario"],
                              outline=COLORI["primario_soft"], width=5)
            badge.create_text(19, 19, text=str(numero), fill="#FFFFFF", font=FONT_BADGE)
            badge.grid(row=0, column=0, rowspan=2 if sottotitolo else 1, sticky="nw", padx=(0, 12))
        else:
            icona = tk.Canvas(testa, width=38, height=38, bg=COLORI["superficie"],
                              highlightthickness=0, bd=0)
            icona.create_oval(1, 1, 37, 37, fill=COLORI["accento_soft"],
                              outline=COLORI["accento_chiaro"], width=2)
            icona.create_text(19, 19, text="\u25c6", fill=COLORI["accento_scuro"],
                              font=FONT_PICCOLO_BOLD)
            icona.grid(row=0, column=0, rowspan=2 if sottotitolo else 1, sticky="nw", padx=(0, 12))
        tk.Label(testa, text=titolo, bg=COLORI["superficie"], fg=COLORI["primario_scuro"],
                 font=FONT_SEZIONE).grid(row=0, column=1, sticky="w")
        if sottotitolo:
            etichetta_sottotitolo = tk.Label(testa, text=sottotitolo, bg=COLORI["superficie"],
                                             fg=COLORI["testo_tenue"], font=FONT_PICCOLO, anchor="w")
            etichetta_sottotitolo.grid(row=1, column=1, sticky="w", pady=(3, 0))
            self._sottotitoli_card.append(etichetta_sottotitolo)
        tk.Frame(cornice, bg=COLORI["superficie_testa"], height=1).grid(row=2, column=0, sticky="ew")
        corpo = tk.Frame(cornice, bg=COLORI["superficie"])
        corpo.grid(row=3, column=0, sticky="nsew", padx=(22, 22), pady=(18, 20))
        corpo.columnconfigure(0, weight=1)
        tk.Frame(cornice, bg=COLORI["ombra"], height=1).grid(
            row=4, column=0, sticky="ew")
        return testa, corpo

    def _riga_percorso(self, card, riga, etichetta, variabile, modo, extra=None):
        tk.Label(card, text=etichetta, bg=COLORI["superficie"], fg=COLORI["primario_scuro"],
                 font=FONT_PICCOLO_BOLD).grid(row=riga, column=0, sticky="w", padx=(2, 12), pady=4)
        voce = ttk.Entry(card, textvariable=variabile)
        voce.grid(row=riga, column=1, sticky="ew", pady=4)
        voce.bind("<Button-3>", lambda evento, v=variabile: self._menu_percorso(evento, v))
        if variabile is self.var_uscita:
            voce.bind("<Return>", lambda _evento: self._uscita_modificata())
            voce.bind("<FocusOut>", lambda _evento: self._uscita_modificata())
        if variabile is self.var_prove:
            voce.bind("<Return>", lambda _evento: self._prove_modificata())
            voce.bind("<FocusOut>", lambda _evento: self._prove_modificata())
        ttk.Button(card, text="Sfoglia...", style="Secondario.TButton",
                   command=lambda: self._scegli_percorso(etichetta, variabile, modo)).grid(
            row=riga, column=2, padx=(10, 0), pady=4)
        if extra:
            testo, comando = extra
            stile = "Pericolo.TButton" if testo.startswith("Svuota") else "Strumento.TButton"
            ttk.Button(card, text=testo, style=stile, command=comando).grid(
                row=riga, column=3, padx=(6, 0), pady=4)

    def _copia_testo(self, testo):
        if not testo:
            return
        self.clipboard_clear()
        self.clipboard_append(testo)
        self.update_idletasks()

    def _menu_percorso(self, evento, variabile):
        """Menu del tasto destro sui campi percorso: copia il percorso o apri la cartella."""
        testo = variabile.get().strip()
        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label="Copia percorso", state="normal" if testo else "disabled",
                         command=lambda: (self._copia_testo(testo), self._stato("Percorso copiato.")))

        def apri_cartella():
            try:
                percorso = Path(testo)
            except (OSError, ValueError):
                return
            self._apri(percorso if percorso.is_dir() else percorso.parent)

        menu.add_command(label="Apri cartella", state="normal" if testo else "disabled",
                         command=apri_cartella)
        try:
            menu.tk_popup(evento.x_root, evento.y_root)
        finally:
            menu.grab_release()
            menu.destroy()

    def _uscita_modificata(self):
        """Percorso di uscita digitato a mano: aggiorna elenco e preferenze."""
        self.var_conferma.set(False)
        self._aggiorna_tabella()
        self._aggiorna_stato_bundle()
        self._aggiorna_pulsanti()
        self._salva_impostazioni()

    def _prove_modificata(self):
        """Cartella prove digitata a mano: riepiloga i file trovati e salva le preferenze."""
        self.var_conferma.set(False)
        self._riepiloga_cartella_prove()
        self._aggiorna_pulsanti()
        self._salva_impostazioni()

    def _riepiloga_cartella_prove(self, avvisa=False):
        """Dice subito quanti file supportati ci sono nella cartella prove scelta."""
        testo = self.var_prove.get().strip()
        if not testo:
            return
        try:
            percorso = Path(testo)
            esiste = _esiste(percorso)
        except (OSError, ValueError):
            percorso = None
            esiste = False
        if not esiste:
            self._stato(f"Cartella prove non trovata: {testo}")
            if avvisa:
                messagebox.showwarning("Cartella prove", f"Non esiste:\n{testo}")
            return
        try:
            prove = lotto.elenco_prove(percorso)
        except (OSError, RuntimeError) as errore:
            self._stato(f"Cartella prove non leggibile: {errore}")
            if avvisa:
                messagebox.showwarning("Cartella prove", str(errore))
            return
        if not prove:
            messaggio = ("Nessuna prova supportata in questa cartella (formati: .txt, .docx, .odt, "
                         ".pdf, immagini .png/.jpg/.jpeg/.tif/.tiff/.webp/.bmp).")
            if percorso.is_dir():
                try:
                    voci = list(percorso.iterdir())
                except OSError:
                    voci = []
                estensioni = sorted({f.suffix.lower() or "(senza estensione)"
                                     for f in voci if f.is_file()})
                if estensioni:
                    messaggio += f" File presenti non supportati: {', '.join(estensioni)}."
                if any(f.is_dir() for f in voci):
                    messaggio += " Le sottocartelle non vengono lette."
            self._stato("Nessuna prova supportata nella cartella indicata.")
            if avvisa:
                messagebox.showwarning("Nessuna prova trovata", messaggio)
            return
        estensioni = {}
        for file in prove:
            estensioni[file.suffix.lower()] = estensioni.get(file.suffix.lower(), 0) + 1
        dettaglio = ", ".join(f"{n} {ext}" for ext, n in sorted(estensioni.items()))
        self._stato(f"Cartella prove: {len(prove)} file trovati ({dettaglio}). "
                    "Premi '1) Anonimizza le prove' per elaborarli.")

    def _scegli_percorso(self, etichetta, variabile, modo):
        try:
            attuale = Path(variabile.get()) if variabile.get().strip() else BASE
            partenza = attuale if attuale.is_dir() else attuale.parent
            if not _esiste(partenza):
                partenza = BASE
        except (OSError, ValueError):
            partenza = BASE
        if modo == "dir":
            scelta = filedialog.askdirectory(title=etichetta, initialdir=str(partenza))
        else:
            scelta = filedialog.askopenfilename(
                title=etichetta, initialdir=str(partenza),
                filetypes=[("File di testo", "*.txt *.csv"), ("Tutti i file", "*.*")])
        if scelta:
            variabile.set(scelta)
            if variabile is self.var_uscita:
                self._aggiorna_tabella()
                self._aggiorna_stato_bundle()
            if variabile is self.var_prove:
                self._riepiloga_cartella_prove(avvisa=True)
            self._salva_impostazioni()

    def _card_percorsi(self, contenitore):
        testa, corpo = self._crea_card(
            contenitore, 0, "Percorsi", chiave="percorsi",
            sottotitolo="Scegli profilo, prove, uscita e file di contesto. I percorsi vengono ricordati.")
        ttk.Button(testa, text="Ripristina demo", style="Secondario.TButton",
                   command=self._usa_demo).grid(row=0, column=2, sticky="e")
        ttk.Button(testa, text="Svuota lotto...", style="Pericolo.TButton",
                   command=self._nuovo_lotto).grid(row=0, column=3, sticky="e", padx=(6, 0))
        corpo.columnconfigure(1, weight=1)
        ttk.Label(corpo, text="Profilo di valutazione:").grid(row=0, column=0, sticky="w", padx=(2, 8), pady=3)
        self.var_profilo = tk.StringVar(value="")
        self.cmb_profilo = ttk.Combobox(corpo, textvariable=self.var_profilo, state="readonly", values=[])
        self.cmb_profilo.grid(row=0, column=1, sticky="ew", pady=3)
        ttk.Button(corpo, text="Carica", style="Secondario.TButton",
                   command=self._carica_profilo).grid(row=0, column=2, padx=(8, 0), pady=3)
        ttk.Button(corpo, text="Nuovo...", style="Secondario.TButton",
                   command=self._nuovo_profilo).grid(row=0, column=3, padx=(6, 0), pady=3)
        self._aggiorna_profili()
        tk.Frame(corpo, bg=COLORI["bordo"], height=1).grid(
            row=1, column=0, columnspan=4, sticky="ew", pady=(9, 5))
        self._riga_percorso(corpo, 2, "Cartella prove:", self.var_prove, "dir")
        self._riga_percorso(corpo, 3, "Elenco studenti (classe.txt):", self.var_classe, "file",
                            extra=("Modifica...",
                                   lambda: self._modifica_file_var(self.var_classe, "Elenco studenti")))
        self._riga_percorso(corpo, 4, "Cartella di uscita:", self.var_uscita, "dir")
        self._riga_percorso(corpo, 5, "Consegna (opzionale):", self.var_consegna, "file",
                            extra=("Modifica...", lambda: self._modifica_file_var(self.var_consegna, "Consegna")))
        self._riga_percorso(corpo, 6, "Griglia di valutazione (opzionale):", self.var_griglia, "file",
                            extra=("Modifica...", lambda: self._modifica_file_var(self.var_griglia, "Griglia")))
        self._riga_percorso(corpo, 7, "Termini extra (opzionale):", self.var_elenco, "file",
                            extra=("Modifica...",
                                   lambda: self._modifica_file_var(self.var_elenco, "Termini extra")))
        self._riga_percorso(corpo, 8, "Istruzioni per l'IA (opzionale):", self.var_istruzioni, "file",
                            extra=("Modifica...",
                                   lambda: self._modifica_file_var(self.var_istruzioni,
                                                                   "Istruzioni per l'IA")))
        ttk.Label(corpo, text="I percorsi scelti e il profilo vengono ricordati per il prossimo avvio.",
                  style="Tenue.TLabel").grid(row=9, column=0, columnspan=4, sticky="w", pady=(7, 0))

    def _usa_demo(self):
        self.var_prove.set(_valore_iniziale(DEMO / "prove", BASE / "prove"))
        self.var_classe.set(_valore_iniziale(DEMO / "classe.txt", BASE / "classe.txt"))
        self.var_uscita.set(_valore_iniziale(DEMO / "uscita", BASE / "uscita-classe"))
        self.var_consegna.set(_valore_iniziale(DEMO / "consegna.txt", BASE / "consegna.txt"))
        self.var_griglia.set(_valore_iniziale(DEMO / "griglia.txt", BASE / "griglia.txt"))
        self.var_istruzioni.set("")
        self.var_elenco.set("")
        self.var_conferma.set(False)
        self._aggiorna_tabella()
        self._aggiorna_stato_bundle()
        self._aggiorna_pulsanti()
        self._stato("Percorsi della demo ripristinati.")

    def _aggiorna_profili(self):
        nomi = profili.elenco_profili(BASE)
        self.cmb_profilo.configure(values=nomi)
        if self.var_profilo.get() in nomi:
            return
        iniziale = getattr(self, "_profilo_iniziale", "")
        if iniziale in nomi:
            self.var_profilo.set(iniziale)
        else:
            self.var_profilo.set(nomi[0] if nomi else "")

    def _carica_profilo(self):
        nome = self.var_profilo.get().strip()
        if not nome:
            messagebox.showinfo("Profilo", "Nessun profilo disponibile: creane uno con 'Nuovo...'.")
            return
        try:
            percorsi = profili.percorsi_profilo(BASE, nome)
        except ValueError as errore:
            messagebox.showwarning("Profilo non valido", str(errore))
            self._aggiorna_profili()
            return
        if not percorsi["consegna"].exists():
            messagebox.showwarning("Profilo non trovato", f"Il profilo '{nome}' non ha i file attesi.")
            self._aggiorna_profili()
            return
        self.var_consegna.set(str(percorsi["consegna"]))
        self.var_griglia.set(str(percorsi["griglia"]))
        self.var_istruzioni.set(str(percorsi["istruzioni"]))
        self._salva_impostazioni()
        self._profilo_iniziale = nome
        promemoria = " - premi 2) per rigenerare il file per l'IA" if self._bundle().exists() else ""
        self._aggiorna_stato_bundle()
        self._aggiorna_pulsanti()
        self._stato(f"Profilo '{nome}' caricato: consegna, griglia e istruzioni aggiornati"
                    f"{promemoria}.")

    def _nuovo_profilo(self):
        nome = simpledialog.askstring("Nuovo profilo",
                                      "Nome del profilo (es. Tema argomentativo):", parent=self)
        if not nome or not nome.strip():
            return
        pulito = profili.nome_profilo_sicuro(nome)
        if (BASE / profili.CARTELLA_PROFILI / pulito).exists():
            messagebox.showinfo("Profilo esistente", f"Esiste gia' un profilo chiamato '{pulito}'.")
            return
        modelli = {"consegna": "consegna_modello.txt", "griglia": "griglia_modello.txt",
                   "istruzioni": "istruzioni_aggiuntive_modello.txt"}
        testi = {}
        for chiave, variabile in (("consegna", self.var_consegna), ("griglia", self.var_griglia),
                                  ("istruzioni", self.var_istruzioni)):
            testo = ""
            try:
                percorso = Path(variabile.get().strip()) if variabile.get().strip() else None
            except (OSError, ValueError):
                percorso = None
            if percorso and _esiste(percorso):
                try:
                    testo = leggi_testo_limitato(percorso, MAX_FILE_CONFIGURAZIONE,
                                                 "file di profilo")
                except (OSError, RuntimeError):
                    testo = ""
            if not testo.strip():
                modello = BASE / "modelli" / modelli[chiave]
                if modello.exists():
                    try:
                        testo = leggi_testo_limitato(modello, MAX_FILE_CONFIGURAZIONE,
                                                     "modello di profilo")
                    except (OSError, RuntimeError):
                        testo = ""
            testi[chiave] = testo
        try:
            esito = profili.crea_profilo(BASE, pulito, **testi)
        except (OSError, FileExistsError) as errore:
            messagebox.showerror("Profilo non creato", str(errore))
            return
        self._aggiorna_profili()
        self.var_profilo.set(esito["nome"])
        self._carica_profilo()
        self._stato(f"Creato il profilo '{esito['nome']}'.")

    def _card_passo1(self, contenitore):
        _testa, corpo = self._crea_card(
            contenitore, 1, "Anonimizza e rivedi", numero=1, chiave="passo1",
            sottotitolo="Avvia l'anonimizzazione, controlla l'elenco e apri i testi da revisionare.")
        strumenti = ttk.Frame(corpo, style="Card.TFrame")
        strumenti.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        azioni_testa = (
            ("Apri revisione", lambda: self._apri(self._uscita() / CARTELLA_REVISIONE)),
            ("Apri rapporto", lambda: self._apri(self._uscita() / lotto.FILE_RAPPORTO)),
            ("Esporta HTML", self._esporta_rapporto_html),
            ("Sostituzioni", self._mostra_sostituzioni),
            ("Cifra mappa", self._cifra_mappa),
            ("Decifra mappa", self._decifra_mappa),
            ("Diff", self._mostra_diff),
            ("Cerca nelle prove", self._cerca_nelle_prove),
            ("Scansiona privacy", self._scansiona_revisione),
        )
        for indice, (testo, comando) in enumerate(azioni_testa):
            ttk.Button(strumenti, text=testo, style="Strumento.TButton",
                       command=comando).grid(
                row=indice // 3, column=indice % 3, sticky="ew", padx=(0, 6), pady=(0, 5))
        for colonna in range(3):
            strumenti.columnconfigure(colonna, weight=1)

        barra = ttk.Frame(corpo, style="Card.TFrame")
        barra.grid(row=1, column=0, sticky="ew", pady=(0, 6))
        self.btn1 = ttk.Button(barra, text="1) Anonimizza le prove", style="Primario.TButton", command=self._passo1)
        self.btn1.pack(side="left")
        filtro = ttk.Frame(barra, style="Card.TFrame")
        filtro.pack(side="right")
        self.lbl_conteggio = ttk.Label(filtro, text="", style="Tenue.TLabel")
        self.lbl_conteggio.pack(side="left", padx=(0, 12))
        ttk.Label(filtro, text="Cerca:", style="Tenue.TLabel").pack(side="left", padx=(0, 4))
        self.var_filtro.trace_add("write", lambda *_argomenti: self._filtro_cambiato())
        self.ent_filtro = ttk.Entry(filtro, textvariable=self.var_filtro, width=18)
        self.ent_filtro.pack(side="left")
        self.ent_filtro.bind("<Escape>", lambda _evento: self.var_filtro.set(""))

        elenco = ttk.Frame(corpo, style="Card.TFrame")
        elenco.grid(row=2, column=0, sticky="nsew")
        elenco.columnconfigure(0, weight=1)
        self.tree = ttk.Treeview(elenco, columns=tuple(colonna for colonna, _t, _l in COLONNE_ELENCO),
                                 show="headings", height=5, selectmode="browse")
        for colonna, titolo, larghezza in COLONNE_ELENCO:
            self.tree.heading(colonna, text=titolo,
                              command=lambda c=colonna: self._ordina_per(c))
            self.tree.column(colonna, width=_px_zoom(self, larghezza),
                             minwidth=_px_zoom(self, larghezza), anchor="w")
        self.tree.tag_configure("attenzione", foreground=COLORI["attenzione"])
        self.tree.tag_configure("pronta", foreground=COLORI["ok"])
        self.tree.tag_configure("esclusa", foreground=COLORI["testo_tenue"])
        self.tree.tag_configure("dispari", background=COLORI["superficie_alt"])
        self.tree.grid(row=0, column=0, sticky="nsew")
        scorri = ttk.Scrollbar(elenco, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scorri.set)
        scorri.grid(row=0, column=1, sticky="ns")
        # Scroll orizzontale solo nel layout compatto (colonne piu' strette della finestra).
        self.scorri_elenco_orizzontale = ttk.Scrollbar(elenco, orient="horizontal",
                                                       command=self.tree.xview)
        self.tree.configure(xscrollcommand=self.scorri_elenco_orizzontale.set)
        self.scorri_elenco_orizzontale.grid(row=1, column=0, sticky="ew")
        self.scorri_elenco_orizzontale.grid_remove()
        self.tree.bind("<Double-1>", self._apri_da_tabella)
        self.tree.bind("<Return>", self._apri_da_tabella)
        self.tree.bind("<Configure>", self._adatta_scorrimento_elenco, add="+")
        self.tree.bind("<<TreeviewSelect>>", lambda _evento: self._selezione_cambiata())
        self.tree.bind("<Button-3>", self._menu_riga_tabella)
        self.lbl_vuoto = ttk.Label(corpo, text="", style="Tenue.TLabel")
        self.lbl_vuoto.grid(row=3, column=0, sticky="w", pady=(4, 0))

        stati = ttk.Frame(corpo, style="Card.TFrame")
        stati.grid(row=4, column=0, sticky="ew", pady=(9, 0))
        self.lbl_stato_pronte = tk.Label(
            stati, text="", bg=COLORI["ok_sfondo"], fg=COLORI["ok"], font=FONT_CHIP,
            padx=11, pady=4, bd=0, highlightthickness=2,
            highlightbackground=COLORI["ok_sfondo"], highlightcolor=COLORI["accento"],
            cursor="hand2")
        self.lbl_stato_pronte.pack(side="left")
        self.lbl_stato_pronte.bind("<Button-1>", lambda _evento: self._filtra_per_stato("pronta"))
        _rendi_cliccabile(self.lbl_stato_pronte, lambda: self._filtra_per_stato("pronta"))
        self.lbl_stato_attenzione = tk.Label(
            stati, text="", bg=COLORI["attenzione_sfondo"], fg=COLORI["attenzione"],
            font=FONT_CHIP, padx=11, pady=4, bd=0, highlightthickness=2,
            highlightbackground=COLORI["attenzione_sfondo"], highlightcolor=COLORI["accento"],
            cursor="hand2")
        self.lbl_stato_attenzione.pack(side="left", padx=(6, 0))
        self.lbl_stato_attenzione.bind("<Button-1>",
                                       lambda _evento: self._filtra_per_stato("attenzione"))
        _rendi_cliccabile(self.lbl_stato_attenzione,
                          lambda: self._filtra_per_stato("attenzione"))
        self.lbl_stato_escluse = tk.Label(
            stati, text="", bg=COLORI["esclusa_sfondo"], fg=COLORI["testo_tenue"],
            font=FONT_CHIP, padx=11, pady=4, bd=0, highlightthickness=2,
            highlightbackground=COLORI["esclusa_sfondo"], highlightcolor=COLORI["accento"],
            cursor="hand2")
        self.lbl_stato_escluse.pack(side="left", padx=(6, 0))
        self.lbl_stato_escluse.bind("<Button-1>", lambda _evento: self._filtra_per_stato("esclusa"))
        _rendi_cliccabile(self.lbl_stato_escluse, lambda: self._filtra_per_stato("esclusa"))

        azioni = ttk.Frame(corpo, style="Card.TFrame")
        azioni.grid(row=5, column=0, sticky="ew", pady=(8, 0))
        self.btn_modifica = ttk.Button(azioni, text="Modifica testo", style="Secondario.TButton",
                                       command=self._modifica_selezionata, state="disabled")
        self.btn_modifica.pack(side="left")
        self.btn_escludi = ttk.Button(azioni, text="Escludi dal lotto", style="Pericolo.TButton",
                                      command=self._cambia_esclusione, state="disabled")
        self._stile_escludi = "Pericolo.TButton"
        self.btn_escludi.pack(side="left", padx=(6, 0))
        self.btn_studente = ttk.Button(azioni, text="Studente...", style="Secondario.TButton",
                                       command=self._correggi_studente, state="disabled")
        self.btn_studente.pack(side="left", padx=(6, 0))
        ttk.Label(corpo, text="Doppio clic su una riga per aprire il testo (Ctrl+S per salvare). "
                              "Ctrl+F cerca nell'elenco; Esc svuota il filtro; clic sugli indicatori "
                              "per filtrare; F1 apre la guida.",
                  style="Tenue.TLabel", wraplength=900, justify="left").grid(
            row=6, column=0, sticky="w", pady=(5, 0))

    def _card_passo2(self, contenitore):
        _testa, corpo = self._crea_card(
            contenitore, 2, "Crea il file da dare all'agente IA", numero=2, chiave="passo2",
            sottotitolo="Prepara il file unico con le prove revisionate e le regole per l'agente.")
        verifiche = ttk.Frame(corpo, style="Card.TFrame")
        verifiche.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        self.chk_conferma = ttk.Checkbutton(
            verifiche, variable=self.var_conferma, command=self._aggiorna_pulsanti,
            text="Ho letto e corretto i testi in revisione/ (obbligatorio per continuare)")
        self.chk_conferma.pack(anchor="w")
        self.chk_voto = ttk.Checkbutton(
            verifiche, variable=self.var_proponi_voto, command=self._proponi_voto_cambiato,
            text="Chiedi all'IA anche una proposta di voto (non vincolante: approvi o modifichi tu)")
        self.chk_voto.pack(anchor="w", pady=(3, 0))
        barra = ttk.Frame(corpo, style="Card.TFrame")
        barra.grid(row=1, column=0, sticky="ew")
        self.btn2 = ttk.Button(barra, text="2) Crea il file per l'agente IA", style="Primario.TButton",
                               command=self._passo2, state="disabled")
        self.btn2.pack(side="left")
        ttk.Button(barra, text="Apri file per l'IA", style="Secondario.TButton",
                   command=self._apri_bundle).pack(side="left", padx=(8, 0))
        ttk.Button(barra, text="Copia per la chat", style="Secondario.TButton",
                   command=self._copia_bundle).pack(side="left", padx=(6, 0))
        ttk.Button(barra, text="Anteprima", style="Secondario.TButton",
                   command=self._anteprima_bundle).pack(side="left", padx=(6, 0))
        self.lbl_bundle = ttk.Label(corpo, text="", style="Tenue.TLabel")
        self.lbl_bundle.grid(row=2, column=0, sticky="w", pady=(8, 0))
        ttk.Label(corpo, text="Incolla il contenuto in una chat IA: la risposta torna in tabella al punto 3.",
                  style="Tenue.TLabel", wraplength=900, justify="left").grid(
            row=3, column=0, sticky="w", pady=(4, 0))

    def _card_passo3(self, contenitore):
        _testa, corpo = self._crea_card(
            contenitore, 3, "Risposta dell'agente IA e tabella finale", numero=3, chiave="passo3",
            sottotitolo="Incolla la risposta dell'agente: il programma crea CSV e XLSX in locale.")
        barra = ttk.Frame(corpo, style="Card.TFrame")
        barra.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        ttk.Label(barra, text="Incolla o carica la risposta dell'IA:").pack(side="left")
        ttk.Button(barra, text="Carica da file...", style="Secondario.TButton",
                   command=self._carica_risposta).pack(side="right")
        ttk.Button(barra, text="Salva risposta", style="Secondario.TButton",
                   command=self._salva_risposta).pack(side="right", padx=(0, 6))
        contenitore_testo = ttk.Frame(corpo, style="Card.TFrame")
        contenitore_testo.grid(row=1, column=0, sticky="ew")
        contenitore_testo.columnconfigure(0, weight=1)
        self.txt_risposta = tk.Text(
            contenitore_testo, height=4, wrap="word", font=FONT_TESTO, relief="flat",
            bg="#FFFFFF", fg=COLORI["testo"], padx=10, pady=8,
            highlightthickness=1, highlightbackground=COLORI["bordo"],
            highlightcolor=COLORI["primario"])
        self.txt_risposta.grid(row=0, column=0, sticky="ew")
        scorri = ttk.Scrollbar(contenitore_testo, orient="vertical", command=self.txt_risposta.yview)
        self.txt_risposta.configure(yscrollcommand=scorri.set)
        scorri.grid(row=0, column=1, sticky="ns")
        barra2 = ttk.Frame(corpo, style="Card.TFrame")
        barra2.grid(row=2, column=0, sticky="ew", pady=(8, 0))
        self.btn3 = ttk.Button(barra2, text="3) Crea la tabella finale", style="Primario.TButton", command=self._passo3)
        self.btn3.pack(side="left")
        _Tooltip(self.btn1, "Anonimizza le prove: estrae il testo, maschera i nomi e crea i file in revisione/.")
        _Tooltip(self.btn2, "Crea il file da dare all'agente IA, dopo aver corretto i testi in revisione/.")
        _Tooltip(self.btn3, "Unisce la risposta dell'IA ai codici originali e crea la tabella finale.")
        ttk.Button(barra2, text="Apri tabella (Excel)", style="Secondario.TButton",
                   command=self._apri_tabella).pack(side="left", padx=(8, 0))
        ttk.Button(barra2, text="Anteprima tabella", style="Secondario.TButton",
                   command=self._anteprima_tabella).pack(side="left", padx=(6, 0))
        barra3 = ttk.Frame(corpo, style="Card.TFrame")
        barra3.grid(row=3, column=0, sticky="ew", pady=(6, 0))
        ttk.Button(barra3, text="Apri cartella di uscita", style="Secondario.TButton",
                   command=lambda: self._apri(self._uscita())).pack(side="left")
        ttk.Button(barra3, text="Crea schede feedback", style="Secondario.TButton",
                   command=self._esporta_feedback).pack(side="left", padx=(6, 0))
        btn_importa = ttk.Button(barra3, text="Importa da Excel", style="Secondario.TButton",
                                 command=self._importa_da_excel)
        btn_importa.pack(side="left", padx=(6, 0))
        _Tooltip(btn_importa, "Riporta in tabella i voti, le decisioni e le note compilati "
                              "nel file .xlsx (la tabella attuale viene salvata in backup/).")
        self.lbl_esito = ttk.Label(corpo, text="", style="Tenue.TLabel")
        self.lbl_esito.grid(row=4, column=0, sticky="w", pady=(8, 0))
        ttk.Label(corpo, text="La tabella contiene i nomi degli studenti: resta sul computer.",
                  style="Tenue.TLabel").grid(row=5, column=0, sticky="w", pady=(3, 0))

    def _barra_stato(self):
        barra = tk.Frame(self, bg=COLORI["primario_scuro"], highlightthickness=0)
        self.barra_stato = barra
        barra.grid(row=2, column=0, sticky="ew")
        tk.Frame(barra, bg=COLORI["accento"], width=6).pack(side="left", fill="y")
        self.lbl_stato = tk.Label(barra, text="Pronto", bg=COLORI["primario_scuro"],
                                  fg=COLORI["barra_testo"], font=FONT_BASE, anchor="w",
                                  padx=12, pady=8)
        self.lbl_stato.pack(side="left", fill="x", expand=True)
        riservatezza = tk.Frame(barra, bg=COLORI["primario_scuro"])
        riservatezza.pack(side="right", padx=(0, 12))
        tk.Label(riservatezza, text="●", bg=COLORI["primario_scuro"], fg=COLORI["barra_ok"],
                 font=FONT_PICCOLO).pack(side="left", padx=(0, 4))
        self.lbl_riservatezza = tk.Label(
            riservatezza, text=TESTO_RISERVATEZZA,
            bg=COLORI["primario_scuro"], fg=COLORI["barra_testo_tenue"],
            font=FONT_PICCOLO_BOLD, pady=7)
        self.lbl_riservatezza.pack(side="left")
        self.progresso = ttk.Progressbar(barra, mode="indeterminate", length=130,
                                         style="Sottile.Horizontal.TProgressbar")

    # --- percorsi e utilità ------------------------------------------------

    def _uscita(self):
        testo = self.var_uscita.get().strip()
        return Path(testo) if testo else BASE / "uscita-classe"

    def _bundle(self):
        return self._uscita() / lotto.FILE_BUNDLE

    def _tabella(self):
        return self._uscita() / lotto.FILE_VALUTAZIONI

    def _apri(self, percorso):
        """Apre una cartella o un file prodotto dal programma con l'app predefinita.

        Per sicurezza non esegue altri tipi di file: solo cartelle e formati generati qui.
        """
        try:
            percorso = Path(percorso)
        except (OSError, ValueError, TypeError):
            messagebox.showerror("Percorso non valido", f"Impossibile aprire:\n{percorso}")
            return
        try:
            esiste = percorso.exists()
            cartella = percorso.is_dir()
            consentito = cartella or (percorso.is_file()
                                      and percorso.suffix.lower() in ESTENSIONI_APRIBILI)
        except OSError:
            esiste = cartella = consentito = False
        if not esiste:
            messagebox.showinfo("Non trovato", f"Non esiste ancora:\n{percorso}")
            return
        if not consentito:
            messagebox.showinfo(
                "Apertura non consentita",
                "Per sicurezza il programma apre solo cartelle e file di tipo noto "
                f"({', '.join(sorted(ESTENSIONI_APRIBILI))}):\n{percorso}")
            return
        try:
            if hasattr(os, "startfile"):
                os.startfile(str(percorso))
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(percorso)])
            elif sys.platform.startswith("linux"):
                subprocess.Popen(["xdg-open", str(percorso)])
            else:
                messagebox.showinfo("Percorso", str(percorso))
        except OSError as errore:
            messagebox.showerror("Apertura non riuscita", str(errore))

    def _bundle_coerente(self):
        """True se il file per l'IA esiste e riflette la casella 'proposta di voto'."""
        ha_voto = self._bundle_contiene_voto(self._bundle())
        return ha_voto is not None and ha_voto == bool(self.var_proponi_voto.get())

    def _anteprima_bundle(self):
        bundle = self._bundle()
        if not bundle.exists():
            messagebox.showinfo("File mancante", "Premi prima '2) Crea il file per l'agente IA'.")
            return
        AnteprimaTesto(self, bundle, titolo="Anteprima file per l'IA")

    def _testo_bundle(self):
        """Contenuto del file per l'IA (stringa vuota se manca o non e' leggibile)."""
        bundle = self._bundle()
        if not bundle.is_file():
            return ""
        try:
            return leggi_testo_limitato(bundle, lotto.MAX_TESTO_BUNDLE, "file per l'IA")
        except (OSError, RuntimeError):
            return ""

    def _nomi_nel_bundle(self, testo=None):
        """Controllo di fuga: nomi della classe trovati nel file per l'IA (dovrebbe essere vuoto)."""
        classe = self.var_classe.get().strip()
        if not classe:
            return []
        try:
            if not Path(classe).is_file():
                return []
        except (OSError, ValueError):
            return []
        if testo is None:
            testo = self._testo_bundle()
        if not testo:
            return []
        try:
            nomi = lotto.carica_classe(classe)
        except (OSError, RuntimeError):
            return []
        return lotto.trova_studenti(testo, nomi)

    def _conferma_nomi_nel_bundle(self, domanda):
        """True se si puo' procedere: avvisa per nomi della classe o dati personali residui."""
        testo = self._testo_bundle()
        nomi = self._nomi_nel_bundle(testo)
        residui = anonimizza.dati_personali_residui(testo)
        if not nomi and not residui:
            return True
        parti = []
        if nomi:
            parti.append("Nel file per l'IA compaiono nomi della classe: " + ", ".join(nomi) + ".")
        if residui:
            esempi = ", ".join(f"{categoria}: {valore}" for categoria, valore in residui[:5])
            altro = f" (e altri {len(residui) - 5})" if len(residui) > 5 else ""
            parti.append("Restano dati personali riconoscibili: " + esempi + altro + ".")
        parti.append("Controlla i testi in revisione/ e rigenera il file (punto 2).")
        return bool(messagebox.askyesno(
            "Dati personali nel file per l'IA",
            "\n".join(parti) + "\n" + domanda,
            default=messagebox.NO))

    def _apri_bundle(self):
        if not self._bundle().exists():
            messagebox.showinfo("File mancante", "Premi prima '2) Crea il file per l'agente IA'.")
            return
        if not self._bundle_coerente():
            messagebox.showwarning(
                "File per l'IA non aggiornato",
                "Il file non corrisponde alla casella 'proposta di voto' attuale.\n"
                "Premi '2) Crea il file per l'agente IA' per rigenerarlo prima di usarlo.")
            return
        if not self._conferma_nomi_nel_bundle("Aprire comunque?"):
            return
        self._apri(self._bundle())

    def _apri_tabella(self):
        if not self._tabella().exists():
            messagebox.showinfo("File mancante", "Premi prima '3) Crea la tabella finale'.")
            return
        xlsx = self._uscita() / FILE_VALUTAZIONI_XLSX
        self._apri(xlsx if xlsx.exists() else self._tabella())

    def _ripristina_backup_tabella(self):
        """Apre l'elenco dei backup del lotto (tabella e mappa) con anteprima e ripristino."""
        uscita = self._uscita()
        if not (trascodifica.elenco_backup_tabella(uscita) or lotto.elenco_backup_mappa(uscita)):
            messagebox.showinfo("Backup", "Nessun backup in backup/.")
            return
        finestra = FinestraBackup(self, uscita, al_ripristino=self._dopo_ripristino_backup)
        finestra.focus_set()

    def _dopo_ripristino_backup(self, info):
        self._aggiorna_tabella()
        self._aggiorna_stepper()
        nome = info["backup_scelto"].name
        if info.get("tipo") == "mappa":
            self.lbl_esito.configure(text=f"Mappa ripristinata da backup: {nome}")
            self._stato(f"Mappa ripristinata dal backup {nome}.")
        else:
            self.lbl_esito.configure(text=f"Tabella ripristinata da backup: {nome}")
            self._stato(f"Tabella ripristinata dal backup {nome}.")

    def _importa_da_excel(self):
        """Riporta nella tabella CSV i voti, le decisioni e le note compilati nel file Excel."""
        uscita = self._uscita()
        if not self._tabella().exists():
            messagebox.showinfo("Tabella mancante", "Premi prima '3) Crea la tabella finale'.")
            return
        if not (uscita / FILE_VALUTAZIONI_XLSX).is_file():
            messagebox.showinfo(
                "Excel mancante",
                f"Non trovo {FILE_VALUTAZIONI_XLSX}.\n"
                "Apri la tabella con Excel, compila e salva nella stessa cartella, poi riprova.")
            return
        try:
            esito = trascodifica.importa_modifiche_tabella(uscita)
        except (OSError, RuntimeError, ValueError) as errore:
            messagebox.showerror("Importazione non riuscita", str(errore))
            return
        self._aggiorna_tabella()
        self._riepiloga_tabella()
        if esito["backup"]:
            # Serve per "Annulla ultima importazione da Excel" nella stessa sessione.
            self._ultimo_backup_import = Path(esito["backup"][0])
        if not esito["modificate"]:
            self.lbl_esito.configure(text="Nessuna modifica da importare dall'Excel.")
            self._stato("Nessuna modifica da importare: la tabella e' gia' allineata all'Excel.")
        else:
            self.lbl_esito.configure(
                text=(f"Importate {esito['modificate']} modifiche da Excel "
                      f"in {esito['righe_modificate']} righe."))
            self._stato(f"Importate {esito['modificate']} modifiche da Excel in "
                        f"{esito['righe_modificate']} righe (copia precedente in backup/).")
        if esito["sconosciuti"]:
            elenco = ", ".join(esito["sconosciuti"][:20])
            altro = " ..." if len(esito["sconosciuti"]) > 20 else ""
            messagebox.showinfo(
                "Codici sconosciuti",
                "L'Excel contiene righe con codici non presenti in tabella (ignorate): "
                + elenco + altro)

    def _annulla_importazione(self):
        """Riporta la tabella CSV allo stato precedente l'ultima importazione da Excel."""
        backup = getattr(self, "_ultimo_backup_import", None)
        try:
            disponibile = backup is not None and Path(backup).is_file()
        except OSError:
            disponibile = False
        if not disponibile:
            messagebox.showinfo(
                "Annulla importazione",
                "Non c'e' un'importazione da Excel da annullare in questa sessione.\n"
                "Per tornare a una tabella precedente usa 'Ripristina da backup...'.")
            return
        if not messagebox.askyesno(
                "Annulla importazione",
                f"Riportare la tabella CSV allo stato precedente l'importazione "
                f"({Path(backup).name})?\n\n"
                "Il file Excel compilato non viene modificato; la tabella attuale viene "
                "salvata in backup/."):
            return
        try:
            esito = trascodifica.annulla_importazione(self._uscita(), backup)
        except (OSError, RuntimeError, ValueError) as errore:
            messagebox.showerror("Annulla importazione non riuscita", str(errore))
            return
        self._ultimo_backup_import = None
        self._aggiorna_tabella()
        self._riepiloga_tabella()
        self.lbl_esito.configure(
            text=f"Importazione annullata: tabella riportata a {esito['backup_scelto'].name}.")
        self._stato("Importazione da Excel annullata: la tabella CSV e' tornata allo stato precedente.")

    def _cerca_nelle_prove(self):
        """Apre la ricerca/sostituzione su tutti i testi di revisione/."""
        if not lotto.testi_revisione(self._uscita()):
            messagebox.showinfo(
                "Nessun testo",
                "Non ci sono testi in revisione/: esegui prima '1) Anonimizza le prove'.")
            return
        finestra = FinestraCercaRevisione(self, self._uscita(),
                                          al_dopo=self._dopo_sostituzione_blocco)
        finestra.focus_set()

    def _scansiona_revisione(self):
        """Apre la scansione di nomi, dati personali e termini extra nei testi di revisione/."""
        uscita = self._uscita()
        if not lotto.testi_revisione(uscita):
            messagebox.showinfo(
                "Nessun testo",
                "Non ci sono testi in revisione/: esegui prima '1) Anonimizza le prove'.")
            return
        classe = self.var_classe.get().strip() or None
        elenco = self.var_elenco.get().strip() or None
        # Si cercano i nomi solo se l'elenco studenti esiste davvero.
        classe = classe if classe and _esiste(classe) else None
        elenco = elenco if elenco and _esiste(elenco) else None
        finestra = FinestraScansionePrivacy(self, uscita, classe=classe, elenco=elenco,
                                           al_apri=self._apri_codice_revisione)
        finestra.focus_set()

    def _apri_codice_revisione(self, codice):
        """Apre nell'editor il testo revisionato della prova indicata."""
        percorso = self._uscita() / CARTELLA_REVISIONE / f"{codice}.txt"
        if percorso.is_file():
            self._apri_editor(percorso, titolo=f"Revisione prova {codice}")
        else:
            messagebox.showinfo(
                "Testo mancante",
                f"Il testo {codice}.txt non e' piu' presente in revisione/: riscansione l'elenco.")

    def _dopo_sostituzione_blocco(self):
        """Dopo una sostituzione in blocco: elenco aggiornato e conferma revisione da ridare."""
        self._aggiorna_tabella()
        self.var_conferma.set(False)
        self._aggiorna_pulsanti()
        self._aggiorna_stato_bundle()
        self._stato("Testi in revisione/ aggiornati: rileggili e rigenera il file per l'IA (punto 2).")

    def _mostra_controllo(self):
        """Finestra con i controlli da fare prima di condividere il file per l'IA."""
        elenco = self.var_elenco.get().strip() or None
        elenco = elenco if elenco and _esiste(elenco) else None
        finestra = FinestraControllo(
            self, self._uscita(), classe=self.var_classe.get().strip() or None,
            proponi_voto=bool(self.var_proponi_voto.get()), elenco=elenco)
        finestra.focus_set()

    def _esporta_registro_voti(self):
        """Registro compatto dei voti (CSV e XLSX), con nomi oppure anonimo."""
        if not self._tabella().exists():
            messagebox.showinfo("File mancante", "Premi prima '3) Crea la tabella finale'.")
            return
        con_nomi = messagebox.askyesnocancel(
            "Registro voti",
            "Includere nomi e cognomi nel registro?\n\n"
            "Si: registro completo, resta in locale.\n"
            "No: registro anonimo con i soli codici.")
        if con_nomi is None:
            return
        try:
            esito = trascodifica.esporta_registro(self._uscita(), con_nomi=con_nomi)
        except (OSError, RuntimeError) as errore:
            messagebox.showerror("Registro non creato", str(errore))
            return
        self._stato(f"Registro voti ({esito['righe']} righe) salvato in {esito['csv'].name}.")
        if messagebox.askyesno(
                "Registro creato",
                f"Registro voti con {esito['righe']} righe:\n"
                f"{esito['csv'].name}\n{esito['xlsx'].name}\n{esito['html'].name}\n\n"
                "Aprirlo ora?"):
            self._apri(esito["xlsx"])

    def _mostra_statistiche(self):
        """Finestra con grafici di stati, voti e proposte IA del lotto corrente."""
        finestra = FinestraStatistiche(self, self._uscita())
        finestra.focus_set()

    def _verifica_bundle(self):
        """Controllo su richiesta del file per l'IA: nomi della classe e dati personali residui."""
        bundle = self._bundle()
        if not bundle.is_file():
            messagebox.showinfo("File mancante", "Premi prima '2) Crea il file per l'agente IA'.")
            return
        testo = self._testo_bundle()
        nomi = self._nomi_nel_bundle(testo)
        residui = anonimizza.dati_personali_residui(testo)
        righe = [f"File: {bundle.name}",
                 f"Dimensione: {len(testo.encode('utf-8'))} byte",
                 "",
                 "Nomi della classe trovati: " + (", ".join(nomi) if nomi else "nessuno")]
        if residui:
            righe.append("Dati personali riconoscibili:")
            righe += [f"- {categoria}: {valore}" for categoria, valore in residui]
        else:
            righe.append("Dati personali riconoscibili: nessuno")
        righe += ["",
                  "Controllo automatico: se qualcosa compare, correggi i testi in revisione/",
                  "e rigenera il file con il punto 2."]
        AnteprimaTesto(self, titolo="Verifica file per l'IA", nome="verifica_file_ia.txt",
                       contenuto="\n".join(righe))

    def _esporta_rapporto_html(self):
        try:
            destinazione = lotto.esporta_rapporto_html(self._uscita())
        except (OSError, RuntimeError) as errore:
            messagebox.showerror("Esportazione non riuscita", str(errore))
            return
        self._apri(destinazione)
        self._stato(f"Rapporto esportato: {destinazione.name}")

    def _mostra_sostituzioni(self):
        rapporto = self._uscita() / lotto.FILE_RAPPORTO
        if not rapporto.exists():
            messagebox.showinfo("File mancante", "Esegui prima il punto 1) 'Anonimizza le prove'.")
            return
        try:
            testo = leggi_testo_limitato(rapporto, estrai_testo.MAX_TESTO_FILE, "rapporto")
        except (OSError, RuntimeError) as errore:
            messagebox.showerror("Lettura non riuscita", str(errore))
            return
        righe = [riga for riga in testo.splitlines()
                 if "Corrispondenze" in riga or "Sostituzioni:" in riga]
        contenuto = "\n".join(righe) if righe else "(nessuna sostituzione registrata)"
        AnteprimaTesto(self, titolo="Sostituzioni", nome="sostituzioni.txt",
                       contenuto=contenuto)

    def _cifra_mappa(self):
        password = simpledialog.askstring("Cifra mappa", "Password per la mappa:",
                                          show="*", parent=self)
        if not password:
            return
        try:
            destinazione = lotto.cifra_mappa(self._uscita(), password)
        except (OSError, RuntimeError) as errore:
            messagebox.showerror("Cifratura non riuscita", str(errore))
            return
        messagebox.showinfo("Mappa cifrata", f"File creato: {destinazione.name}\n"
                            "La mappa in chiaro e' stata rimossa.\n"
                            "Conserva la password: senza di essa non potrai decifrare la mappa.")

    def _decifra_mappa(self):
        password = simpledialog.askstring("Decifra mappa", "Password:", show="*", parent=self)
        if not password:
            return
        try:
            destinazione = lotto.decifra_mappa(self._uscita(), password)
        except (OSError, RuntimeError) as errore:
            messagebox.showerror("Decifratura non riuscita", str(errore))
            return
        messagebox.showinfo("Mappa decifrata", f"File ripristinato: {destinazione.name}")

    def _mostra_diff(self):
        uscita = self._uscita()
        cartella_rev = uscita / CARTELLA_REVISIONE
        originale = cartella_rev / "testo_originale.txt"
        if not originale.is_file():
            messagebox.showinfo("File mancante", "Esegui prima il punto 1) 'Anonimizza le prove'.")
            return
        anonimi = (sorted(p for p in cartella_rev.glob("*.txt")
                          if p.name not in ("testo_originale.txt", "rapporto_revisione.txt"))
                   if cartella_rev.is_dir() else [])
        try:
            testo_orig = leggi_testo_limitato(originale, MAX_TESTO_DIFF, "testo originale")
            totale = len(testo_orig.encode("utf-8"))
            pezzi = []
            for percorso in anonimi:
                resto = MAX_TESTO_DIFF - totale
                if resto <= 0:
                    raise RuntimeError(
                        f"Il confronto supera il limite di {MAX_TESTO_DIFF} byte: "
                        "dividi le prove in piu' lotti.")
                contenuto = leggi_testo_limitato(percorso, resto, percorso.name)
                totale += len(contenuto.encode("utf-8"))
                pezzi.append(contenuto)
        except (OSError, RuntimeError) as errore:
            messagebox.showerror("Lettura non riuscita", str(errore))
            return
        finestra = FinestraDiff(self, testo_orig, "\n".join(pezzi))
        finestra.focus_set()

    def _copia_bundle(self):
        if not self._bundle().exists():
            messagebox.showinfo("File mancante", "Premi prima '2) Crea il file per l'agente IA'.")
            return
        if not self._bundle_coerente():
            messagebox.showwarning(
                "File per l'IA non aggiornato",
                "Il file non corrisponde alla casella 'proposta di voto' attuale.\n"
                "Premi '2) Crea il file per l'agente IA' per rigenerarlo prima di copiarlo.")
            return
        if not self._conferma_nomi_nel_bundle("Copiare comunque negli appunti?"):
            return
        try:
            testo = leggi_testo_limitato(self._bundle(), lotto.MAX_TESTO_BUNDLE,
                                         "file per l'IA")
        except (OSError, RuntimeError) as errore:
            messagebox.showerror("Lettura non riuscita", str(errore))
            return
        self._copia_testo(testo)
        self._stato(f"Copiati negli appunti {len(testo)} caratteri: incollali nella chat dell'IA.")

    @staticmethod
    def _leggi_risposta_file(percorso):
        """Legge al massimo la prima parte della risposta IA; restituisce (testo, troncato)."""
        limite = trascodifica.MAX_DIMENSIONE_RISPOSTA
        with Path(percorso).open("rb") as file:
            dati = file.read(limite + 1)
        troncato = len(dati) > limite
        return dati[:limite].decode("utf-8-sig", errors="replace"), troncato

    def _carica_risposta_precedente(self):
        percorso = self._uscita() / lotto.FILE_RISPOSTA
        if not percorso.exists():
            return
        try:
            testo, troncato = self._leggi_risposta_file(percorso)
        except OSError:
            return
        testo = testo.strip()
        if testo and not self.txt_risposta.get("1.0", "end-1c").strip():
            self.txt_risposta.insert("1.0", testo)
            messaggio = "Caricata la risposta precedente da risposta_agente.txt."
            if troncato:
                messaggio += " (file oltre 2 MB: caricata solo la prima parte)"
            self._stato(messaggio)

    def _carica_risposta(self):
        partenza = self._uscita().parent if self._uscita().parent.exists() else BASE
        percorso = filedialog.askopenfilename(
            title="Scegli il file con la risposta dell'IA", initialdir=str(partenza),
            filetypes=[("File di testo", "*.txt *.csv *.md"), ("Tutti i file", "*.*")])
        if not percorso:
            return
        percorso_obj = Path(percorso)
        try:
            testo, troncato = self._leggi_risposta_file(percorso_obj)
        except OSError as errore:
            messagebox.showerror("Lettura non riuscita", str(errore))
            return
        self.txt_risposta.delete("1.0", "end")
        self.txt_risposta.insert("1.0", testo)
        messaggio = f"Risposta dell'IA caricata da: {percorso_obj.name}"
        if troncato:
            messaggio += " (file oltre 2 MB: caricata solo la prima parte)"
        self._stato(messaggio)

    def _salva_risposta(self):
        """Salva il testo incollato in risposta_agente.txt senza creare la tabella."""
        testo = self.txt_risposta.get("1.0", "end-1c").strip()
        if not testo:
            messagebox.showwarning("Risposta mancante", "Incolla o carica prima la risposta dell'IA.")
            return
        if len(testo.encode("utf-8")) > trascodifica.MAX_DIMENSIONE_RISPOSTA:
            messagebox.showwarning(
                "Risposta troppo grande",
                "La risposta supera il limite di 2 MB: riducila o dividila in piu' parti.")
            return
        uscita = self._uscita()
        percorso = uscita / lotto.FILE_RISPOSTA
        try:
            uscita.mkdir(parents=True, exist_ok=True)
            scrivi_testo_sicuro(percorso, testo + "\n")
        except OSError as errore:
            messagebox.showerror("Salvataggio non riuscito", str(errore))
            return
        self._stato(f"Risposta dell'IA salvata in {percorso.name}.")

    def _anteprima_tabella(self):
        """Mostra la tabella in una finestra strutturata (filtro, righe, dettaglio)."""
        tabella = self._tabella()
        if not tabella.exists():
            messagebox.showinfo("Tabella mancante", "Premi prima '3) Crea la tabella finale'.")
            return
        try:
            righe = leggi_righe_csv(tabella)
        except (OSError, RuntimeError, csv.Error) as errore:
            messagebox.showerror("Lettura non riuscita", str(errore))
            return
        FinestraTabella(self, tabella, righe)

    def _modifica_file_var(self, variabile, titolo):
        testo = variabile.get().strip()
        if not testo:
            messagebox.showinfo(titolo, "Indica prima il file con 'Sfoglia...'.")
            return
        try:
            percorso = Path(testo)
        except (OSError, ValueError):
            messagebox.showerror("Percorso non valido", f"Il percorso indicato non e' valido:\n{testo}")
            return
        self._apri_editor(percorso, titolo)

    def _apri_editor(self, percorso, titolo=None):
        try:
            percorso = Path(percorso)
        except (OSError, ValueError, TypeError):
            messagebox.showerror("Percorso non valido", f"Impossibile aprire il file:\n{percorso}")
            return
        try:
            chiave = os.path.normcase(str(percorso.resolve()))
        except (OSError, RuntimeError):
            chiave = os.path.normcase(str(percorso.absolute()))
        esistente = self._editori.get(chiave)
        if esistente is not None and esistente.winfo_exists():
            esistente.deiconify()
            esistente.lift()
            esistente.focus_force()
            return

        def dopo_salvataggio():
            self._aggiorna_tabella()
            self._salva_impostazioni()
            self._stato(f"Salvato: {percorso.name}")

        editor = EditorTesto(self, percorso, titolo=titolo, al_salvataggio=dopo_salvataggio)
        self._editori[chiave] = editor
        editor.bind("<Destroy>", lambda evento, chiave=chiave, finestra=editor:
                    self._editor_chiuso(evento, chiave, finestra), add="+")

    def _editor_chiuso(self, evento, chiave, finestra):
        if evento.widget is finestra and self._editori.get(chiave) is finestra:
            del self._editori[chiave]

    def _codice_selezionato(self):
        selezione = self.tree.selection()
        if not selezione:
            return None
        return self.tree.item(selezione[0], "values")[0]

    def _menu_riga_tabella(self, evento):
        """Menu del tasto destro su una riga dell'elenco prove."""
        riga = self.tree.identify_row(evento.y)
        if not riga:
            return
        self.tree.selection_set(riga)
        self._selezione_cambiata()
        codice = self.tree.item(riga, "values")[0]
        stato = self._stati_correnti.get(codice, "mancante")
        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label="Apri testo (doppio clic)",
                         command=self._apri_da_tabella)
        menu.add_command(label="Copia codice",
                         command=lambda: (self._copia_testo(codice),
                                          self._stato(f"Codice {codice} copiato.")))
        if stato == "pronta":
            menu.add_command(label="Escludi dal lotto",
                             command=self._cambia_esclusione)
        elif stato == "esclusa":
            menu.add_command(label="Reincludi nel lotto",
                             command=self._cambia_esclusione)
        menu.add_separator()
        menu.add_command(label="Correggi studente...",
                         command=self._correggi_studente)
        try:
            menu.tk_popup(evento.x_root, evento.y_root)
        finally:
            menu.grab_release()
            menu.destroy()

    def _apri_da_tabella(self, _evento=None):
        codice = self._codice_selezionato()
        if not codice:
            return
        file_testo = self._revisione_file.get(codice)
        stato = self._stati_correnti.get(codice, "mancante")
        if file_testo and stato == "pronta":
            self._apri_editor(file_testo, titolo=f"Revisione prova {codice}")
        elif file_testo and stato == "esclusa":
            messagebox.showinfo("Prova esclusa",
                                f"{codice} e' esclusa dal lotto: premi 'Reincludi nel lotto' per riaprirla.")
        else:
            messagebox.showinfo("Testo mancante", "Esegui prima il punto 1) 'Anonimizza le prove'.")

    def _modifica_selezionata(self):
        """Pulsante 'Modifica testo': stessa logica del doppio clic sull'elenco."""
        self._apri_da_tabella()

    # --- stato della finestra ------------------------------------------------

    def _correggi_studente(self):
        """Corregge a mano l'abbinamento codice -> studente (es. quando compare DA_ABBINARE)."""
        codice = self._codice_selezionato()
        if not codice:
            return
        attuale = self._studenti.get(codice, "")
        nuovo = simpledialog.askstring(f"Studente per {codice}",
                                       "Nome e cognome dello studente:",
                                       initialvalue=attuale, parent=self)
        if nuovo is None or not nuovo.strip():
            return
        try:
            aggiornato = lotto.imposta_studente(self._uscita(), codice, nuovo)
        except (OSError, RuntimeError) as errore:
            messagebox.showerror("Mappa non aggiornata", str(errore))
            return
        if not aggiornato:
            messagebox.showwarning("Mappa non aggiornata", "Codice non trovato nella mappa locale.")
            return
        self._aggiorna_tabella(codice)
        self._stato(f"{codice}: studente aggiornato in '{nuovo.strip()}'.")

    def _cambia_esclusione(self):
        codice = self._codice_selezionato()
        if not codice:
            return
        uscita = self._uscita()
        revisione = uscita / CARTELLA_REVISIONE
        try:
            if lotto.e_esclusa(revisione, codice):
                if lotto.reintegra_prova(uscita, codice):
                    self._stato(f"{codice}: prova reintegrata nel lotto.")
            else:
                if lotto.escludi_prova(uscita, codice):
                    self._stato(f"{codice}: prova esclusa dal lotto (potrai reintegrarla).")
        except OSError as errore:
            messagebox.showerror("Esclusione non riuscita",
                                 f"Il file non e' stato rinominato: {errore}")
            return
        self._aggiorna_tabella(codice)

    def _ordina_per(self, colonna):
        """Ordinamento dell'elenco al clic sull'intestazione (secondo clic: inverso)."""
        attuale, inverso = self._ordinamento
        self._ordinamento = (colonna, not inverso if colonna == attuale else False)
        self._aggiorna_tabella()

    def _righe_mappa(self, file_mappa):
        """Legge la mappa locale una sola volta, finche' il file non cambia (filtro piu' rapido)."""
        try:
            stato = file_mappa.stat()
        except OSError:
            self._cache_mappa = (None, {})
            return {}
        firma = (str(file_mappa), stato.st_mtime_ns, stato.st_size)
        if firma == self._cache_mappa[0]:
            return self._cache_mappa[1]
        righe = lotto.leggi_mappa(file_mappa)
        self._cache_mappa = (firma, righe)
        return righe

    def _voti_tabella(self, percorso):
        """Voti del docente per codice, riletti solo se la tabella cambia (colonna elenco)."""
        try:
            stato = percorso.stat()
        except OSError:
            self._cache_voti = (None, {})
            return {}
        firma = (str(percorso), stato.st_mtime_ns, stato.st_size)
        if firma == self._cache_voti[0]:
            return self._cache_voti[1]
        try:
            righe = leggi_righe_csv(percorso)
        except (OSError, RuntimeError, csv.Error):
            righe = []
        voti = {}
        for riga in righe:
            codice = (riga.get("codice") or "").strip()
            if codice:
                # Cella sempre breve e su una riga: la colonna resta leggibile.
                voti[codice] = " ".join((riga.get("voto_docente") or "").split())[:40]
        self._cache_voti = (firma, voti)
        return voti

    def _filtra_per_stato(self, stato):
        """Clic sul riepilogo: mostra solo quello stato; un secondo clic toglie il filtro."""
        self._filtro_stato = None if self._filtro_stato == stato else stato
        self._aggiorna_tabella()

    def _aggiorna_tabella(self, codice_selezionato=None):
        if codice_selezionato is None and self.tree.selection():
            codice_selezionato = self.tree.item(self.tree.selection()[0], "values")[0]
        figli = self.tree.get_children()
        if figli:
            self.tree.delete(*figli)
        self._revisione_file.clear()
        self._studenti.clear()
        uscita = self._uscita()
        revisione = uscita / CARTELLA_REVISIONE
        file_mappa = uscita / lotto.FILE_MAPPA
        righe = self._righe_mappa(file_mappa)
        filtro = senza_accenti(self.var_filtro.get().strip()).casefold()
        stati = lotto.stati_prove(revisione, [riga["codice"] for riga in righe.values()])
        self._stati_correnti = stati
        voti = self._voti_tabella(uscita / lotto.FILE_VALUTAZIONI)
        tutte_voci = []
        for riga in righe.values():
            codice = riga["codice"]
            file_testo = revisione / f"{codice}.txt"
            self._revisione_file[codice] = file_testo
            self._studenti[codice] = riga["studente"]
            stato_testo = stati.get(codice, "mancante")
            if stato_testo == "esclusa":
                stato, etichetta = "esclusa dal lotto", "esclusa"
            elif stato_testo == "pronta":
                stato, etichetta = "pronta per la revisione", "pronta"
            else:
                stato, etichetta = "manca il testo: esegui il punto 1", "attenzione"
            # Normalizza una sola volta per riga: filtro e ordinamento riusano queste chiavi.
            campi = (codice, riga["studente"], riga["file_originale"], stato,
                     voti.get(codice, ""))
            chiavi = tuple(senza_accenti(str(campo)).casefold() for campo in campi)
            tutte_voci.append((*campi, etichetta, chiavi))
        pronte = da_controllare = escluse = 0
        for _codice, studente, _file, _stato, _voto, etichetta, _chiavi in tutte_voci:
            if etichetta == "esclusa":
                escluse += 1
            elif etichetta == "pronta" and studente != "DA_ABBINARE":
                pronte += 1
            else:
                da_controllare += 1
        voci = []
        for voce in tutte_voci:
            codice, studente, file_originale, _stato, voto, etichetta, chiavi = voce
            pronta = etichetta == "pronta" and studente != "DA_ABBINARE"
            if filtro and not any(filtro in chiave for chiave in chiavi[:3]):
                continue
            if self._filtro_stato == "pronta" and not pronta:
                continue
            if self._filtro_stato == "attenzione" and (etichetta == "esclusa" or pronta):
                continue
            if self._filtro_stato == "esclusa" and etichetta != "esclusa":
                continue
            voci.append(voce)
        colonna, inverso = self._ordinamento
        indice = {"codice": 0, "studente": 1, "file": 2, "stato": 3, "voto": 4}.get(colonna, 0)
        voci.sort(key=lambda voce: voce[6][indice], reverse=inverso)
        da_abbinare = sum(1 for voce in voci if voce[1] == "DA_ABBINARE")
        for posizione, voce in enumerate(voci):
            codice, studente, file_originale, stato, voto, etichetta = voce[:6]
            # DA_ABBINARE resta sempre in ambra, senza mescolare tag di colore diversi.
            etichette = ["attenzione"] if studente == "DA_ABBINARE" else [etichetta]
            if posizione % 2:
                etichette.append("dispari")
            elemento = self.tree.insert("", "end",
                                        values=(codice, studente, file_originale, stato, voto),
                                        tags=tuple(etichette))
            if codice == codice_selezionato:
                self.tree.selection_set(elemento)
        for nome, titolo, _larghezza in COLONNE_ELENCO:
            freccia = ""
            if nome == colonna:
                freccia = " \u25bc" if inverso else " \u25b2"
            self.tree.heading(nome, text=titolo + freccia)
        conteggio = (f"{len(voci)} di {len(righe)} prove"
                     if (filtro or self._filtro_stato) else f"{len(righe)} prove")
        if da_abbinare:
            conteggio += f" - {da_abbinare} da abbinare"
        self.lbl_conteggio.configure(text=conteggio)
        self.lbl_stato_pronte.configure(text=f"● Pronte: {pronte}")
        self.lbl_stato_attenzione.configure(text=f"● Da controllare: {da_controllare}")
        self.lbl_stato_escluse.configure(text=f"● Escluse: {escluse}")
        if not voci:
            self.lbl_vuoto.configure(
                text="Nessuna prova da mostrare: cambia il filtro o premi '1) Anonimizza le prove'.")
        else:
            self.lbl_vuoto.configure(text="")
        for stato_chiave, etichetta_widget, sfondo, attivo in (
            ("pronta", self.lbl_stato_pronte, COLORI["ok_sfondo"], COLORI["ok"]),
            ("attenzione", self.lbl_stato_attenzione, COLORI["attenzione_sfondo"],
             COLORI["attenzione"]),
            ("esclusa", self.lbl_stato_escluse, COLORI["esclusa_sfondo"], COLORI["testo_tenue"]),
        ):
            etichetta_widget.configure(
                highlightbackground=attivo if self._filtro_stato == stato_chiave else sfondo)
        self._selezione_cambiata()

    def _selezione_cambiata(self):
        selezione = self.tree.selection()
        if self._occupato or not selezione:
            self.btn_modifica.configure(state="disabled")
            if self._stile_escludi != "Pericolo.TButton":
                self.btn_escludi.configure(style="Pericolo.TButton")
                self._stile_escludi = "Pericolo.TButton"
            self.btn_escludi.configure(state="disabled", text="Escludi dal lotto")
            self.btn_studente.configure(state="disabled")
            return
        codice = self.tree.item(selezione[0], "values")[0]
        stato = self._stati_correnti.get(codice, "mancante")
        presente = stato == "pronta"
        esclusa = stato == "esclusa"
        self.btn_modifica.configure(state="normal" if presente else "disabled")
        self.btn_escludi.configure(state="normal" if (presente or esclusa) else "disabled")
        stile_escludi = "Secondario.TButton" if esclusa else "Pericolo.TButton"
        if stile_escludi != self._stile_escludi:
            self.btn_escludi.configure(style=stile_escludi)
            self._stile_escludi = stile_escludi
        self.btn_escludi.configure(text="Reincludi nel lotto" if esclusa else "Escludi dal lotto")
        self.btn_studente.configure(state="normal")

    def _aggiorna_pulsanti(self):
        if self._occupato:
            for pulsante in self._pulsanti:
                pulsante.configure(state="disabled")
            self.btn_modifica.configure(state="disabled")
            self.btn_escludi.configure(state="disabled")
            self.btn_studente.configure(state="disabled")
            return
        self.btn1.configure(state="normal")
        self.btn2.configure(state="normal" if self.var_conferma.get() else "disabled")
        self.btn3.configure(state="normal")
        self._selezione_cambiata()

    def _pulsanti_secondari(self):
        """Pulsanti delle card (esclusi i tre principali e quelli legati alla selezione)."""
        cache = self._cache_pulsanti_secondari
        if cache is not None:
            vivi = []
            for pulsante in cache:
                with contextlib.suppress(tk.TclError):
                    if pulsante.winfo_exists():
                        vivi.append(pulsante)
            if len(vivi) != len(cache):
                self._cache_pulsanti_secondari = vivi
            return vivi
        esclusi = set(self._pulsanti)
        esclusi.update((self.btn_modifica, self.btn_escludi, self.btn_studente))
        annulla = getattr(self, "_btn_annulla", None)
        if annulla is not None:
            esclusi.add(annulla)
        trovati = []

        def visita(widget):
            try:
                figli = widget.winfo_children()
            except tk.TclError:
                return
            for figlio in figli:
                if isinstance(figlio, tk.Toplevel):
                    continue
                if isinstance(figlio, ttk.Button) and figlio not in esclusi:
                    trovati.append(figlio)
                visita(figlio)

        visita(self)
        self._cache_pulsanti_secondari = trovati
        return list(trovati)

    def _abilita_secondari(self, attivo):
        stato = "normal" if attivo else "disabled"
        for pulsante in self._pulsanti_secondari():
            with contextlib.suppress(tk.TclError):
                pulsante.configure(state=stato)

    def _vai_al_filtro(self, _evento=None):
        """Ctrl+F: porta il cursore nel campo di ricerca dell'elenco."""
        self.ent_filtro.focus_set()
        self.ent_filtro.select_range(0, "end")
        self.ent_filtro.icursor("end")

    def _filtro_cambiato(self):
        """Debounce: ricostruisce l'elenco 150 ms dopo l'ultimo tasto premuto."""
        if self._timer_filtro is not None:
            with contextlib.suppress(tk.TclError):
                self.after_cancel(self._timer_filtro)
            self._timer_filtro = None
        with contextlib.suppress(tk.TclError):
            self._timer_filtro = self.after(150, self._aggiorna_dopo_filtro)

    def _aggiorna_dopo_filtro(self):
        self._timer_filtro = None
        self._aggiorna_tabella()

    def _stato(self, testo):
        self.lbl_stato.configure(text=testo)

    @staticmethod
    def _editor_modificato(editor):
        try:
            return editor.winfo_exists() and editor._modificato()
        except tk.TclError:
            return False

    def _chiudi(self):
        if self._occupato and not messagebox.askyesno(
                "Operazione in corso",
                "Un'operazione e' ancora in corso. Chiudere comunque il programma?"):
            return
        modificati = [editor for editor in list(self._editori.values())
                      if self._editor_modificato(editor)]
        if modificati and not messagebox.askyesno(
                "Modifiche non salvate",
                f"Ci sono {len(modificati)} testi modificati e non salvati.\n"
                "Chiudere comunque il programma?"):
            return
        if self._timer_filtro is not None:
            with contextlib.suppress(tk.TclError):
                self.after_cancel(self._timer_filtro)
            self._timer_filtro = None
        self._salva_impostazioni()
        self.destroy()

    def _nuovo_lotto(self):
        uscita = self._uscita()
        if not lotto.cartella_lotto_gestita(uscita):
            messagebox.showinfo(
                "Svuota lotto",
                "La cartella di uscita non e' un lotto creato dal programma: per sicurezza non viene toccata.\n"
                "Scegli un'altra cartella di uscita o svuotala a mano.")
            return
        conferma = messagebox.askyesno(
            "Svuota lotto",
            f"Rimuovere tutti i file del lotto in:\n{uscita}\n\n"
            "Testi in revisione/, mappa, rapporto, file per l'IA e tabella voti.")
        if not conferma:
            return
        self._in_background(lambda: lotto.azzera_lotto(uscita), self._dopo_nuovo_lotto,
                            "Svuotamento del lotto...")

    def _dopo_nuovo_lotto(self, eliminati):
        self.var_conferma.set(False)
        self._filtro_stato = None
        self.txt_risposta.delete("1.0", "end")
        self._aggiorna_tabella()
        self._aggiorna_pulsanti()
        self._aggiorna_stato_bundle()
        self._stato(f"Lotto azzerato: rimossi {len(eliminati)} file.")

    def _in_background(self, azione, dopo, messaggio, progresso=False):
        if self._occupato:
            return
        self._occupato = True
        self._annulla_richiesto = threading.Event()
        self._aggiorna_pulsanti()
        self._abilita_secondari(False)
        self.configure(cursor="watch")
        self._stato(messaggio)
        if progresso:
            self.progresso.configure(mode="determinate", maximum=100, value=0)
            self.progresso.pack(side="right", padx=(0, 8), pady=5)
            if not hasattr(self, "_btn_annulla"):
                self._btn_annulla = ttk.Button(self.barra_stato, text="Annulla",
                                               style="Pericolo.TButton",
                                               command=self._richiedi_annulla)
            self._btn_annulla.pack(side="right", padx=(0, 8), pady=5)
        else:
            self.progresso.configure(mode="indeterminate")
            self.progresso.pack(side="right", padx=(0, 8), pady=5)
            self.progresso.start(12)

        risultati = queue.Queue(maxsize=1)
        # Coda limitata: se la GUI e' lenta gli aggiornamenti intermedi si accumulano
        # al massimo fino al limite e quelli in eccesso vengono scartati (solo display).
        progresso_queue = queue.Queue(maxsize=8) if progresso else None

        def aggiorna(fatto, totale):
            if progresso_queue is not None:
                with contextlib.suppress(queue.Full):
                    progresso_queue.put_nowait((fatto, totale))

        evento_annulla = self._annulla_richiesto

        def lavora():
            try:
                if progresso:
                    risultati.put((azione(aggiorna, evento_annulla), None, None))
                else:
                    risultati.put((azione(), None, None))
            except Exception as eccezione:  # noqa: BLE001 - ogni errore va mostrato nella GUI
                risultati.put((None, eccezione, traceback.format_exc()))

        threading.Thread(target=lavora, daemon=True).start()
        self._attendi_lavoro(dopo, risultati, progresso_queue)

    def _richiedi_annulla(self):
        self._annulla_richiesto.set()
        self._stato("Annullamento richiesto...")

    def _attendi_lavoro(self, dopo, risultati, progresso_queue=None):
        """Polling dal thread della GUI: nessuna chiamata Tk dal thread di lavoro."""
        if progresso_queue is not None:
            try:
                while True:
                    fatto, totale = progresso_queue.get_nowait()
                    if totale:
                        self.progresso.configure(value=int(fatto / totale * 100))
                        self._stato(f"Anonimizzazione in corso... {fatto} di {totale}")
            except queue.Empty:
                pass
            except tk.TclError:
                return
        try:
            esito, errore, traccia = risultati.get_nowait()
        except queue.Empty:
            with contextlib.suppress(tk.TclError):
                self.after(80, lambda: self._attendi_lavoro(dopo, risultati, progresso_queue))
            return
        self._fine_lavoro(dopo, esito, errore, traccia)

    def _fine_lavoro(self, dopo, esito, errore, traccia):
        self._occupato = False
        with contextlib.suppress(tk.TclError):
            self.progresso.stop()
        try:
            self.progresso.pack_forget()
            if hasattr(self, "_btn_annulla"):
                self._btn_annulla.pack_forget()
            self.configure(cursor="")
            self._aggiorna_pulsanti()
            self._abilita_secondari(True)
        except tk.TclError:
            return  # la finestra e' stata chiusa durante l'elaborazione
        if errore is not None:
            if traccia and sys.stderr is not None:
                # console assente (es. avvio con pythonw): resta solo il messaggio in finestra
                print(traccia, file=sys.stderr)
            self._stato("Operazione non riuscita")
            messagebox.showerror("Operazione non riuscita", str(errore))
            return
        self._stato("Pronto")
        with contextlib.suppress(tk.TclError):
            self.bell()
        dopo(esito)

    # --- i tre passi --------------------------------------------------------

    def _problema_cartella_uscita(self):
        """Blocca una cartella di uscita dentro la cartella delle prove: i file generati finirebbero nel lotto."""
        prove = self.var_prove.get().strip()
        if not prove:
            return ""
        try:
            cartella_prove = Path(prove)
        except (OSError, ValueError):
            return ""
        if cartella_prove.is_dir() and _cartella_dentro(self._uscita(), cartella_prove):
            return ("La cartella di uscita e' dentro la cartella delle prove.\n"
                    "Scegli una cartella separata: i file generati non devono finire tra le prove.")
        return ""

    def _percorsi_inesistenti(self):
        """File indicati nei campi opzionali che non esistono piu' (es. impostazioni vecchie)."""
        controlli = (("Elenco studenti", self.var_classe), ("Consegna", self.var_consegna),
                     ("Griglia", self.var_griglia), ("Istruzioni per l'IA", self.var_istruzioni),
                     ("Termini extra", self.var_elenco))
        return [f"{nome}: {variabile.get().strip()}" for nome, variabile in controlli
                if variabile.get().strip() and not _esiste(variabile.get().strip())]

    def _passo1(self):
        prove = self.var_prove.get().strip()
        if not prove or not _esiste(prove):
            messagebox.showwarning("Cartella prove", f"Indica una cartella (o un file) di prove esistente.\n{prove}")
            return
        uscita = self.var_uscita.get().strip()
        if not uscita:
            messagebox.showwarning("Cartella di uscita", "Indica la cartella di uscita.")
            return
        problema = self._problema_cartella_uscita()
        if problema:
            messagebox.showwarning("Cartella di uscita non valida", problema)
            return
        inesistenti = self._percorsi_inesistenti()
        if inesistenti:
            messagebox.showwarning(
                "File non trovati",
                "Questi file indicati non esistono:\n\n" + "\n".join(inesistenti) +
                "\n\nCorreggi i percorsi con 'Sfoglia...' (o svuota i campi).")
            return
        classe = self.var_classe.get().strip() or None
        elenco = self.var_elenco.get().strip() or None

        if self.var_conferma.get():
            self.var_conferma.set(False)
            self._aggiorna_pulsanti()

        def azione(aggiorna=None, annulla=None):
            messaggi = []
            esito = lotto.elabora_lotto(prove, classe=classe, elenco=elenco, uscita=uscita,
                                        conferma_revisione=False, log=messaggi.append,
                                        progresso=aggiorna,
                                        annulla=annulla.is_set if annulla else None)
            return esito, messaggi

        self._in_background(azione, self._dopo_passo1, "Anonimizzazione in corso...",
                            progresso=True)

    def _dopo_passo1(self, esito):
        risultato, _messaggi = esito
        self._cache_mappa = (None, {})
        self.var_conferma.set(False)
        self._aggiorna_tabella()
        self._aggiorna_pulsanti()
        self._salva_impostazioni()
        self._aggiorna_stato_bundle()
        self._stato(f"{len(risultato['prove'])} prove; {risultato['verificati']} testi in revisione/. "
                    "Correggili (doppio clic sulla riga), poi spunta la conferma e premi 2).")
        if risultato["errori"]:
            messagebox.showwarning(
                "Prove senza testo",
                f"{len(risultato['errori'])} prove non hanno prodotto testo: dettagli nel rapporto.")

    def _passo2(self):
        if not self.var_conferma.get():
            messagebox.showwarning(
                "Conferma richiesta",
                "Spunta prima la casella: 'Ho letto e corretto i testi in revisione/'. "
                "La revisione del docente e' obbligatoria.")
            return
        prove = self.var_prove.get().strip()
        if not prove or not _esiste(prove):
            messagebox.showwarning("Cartella prove", f"Indica una cartella di prove esistente.\n{prove}")
            return
        uscita = self.var_uscita.get().strip()
        if not uscita:
            messagebox.showwarning("Cartella di uscita", "Indica la cartella di uscita.")
            return
        problema = self._problema_cartella_uscita()
        if problema:
            messagebox.showwarning("Cartella di uscita non valida", problema)
            return
        if not lotto.testi_revisione(uscita):
            # testo_originale.txt non basta: servono testi di prove da inviare all'IA.
            messagebox.showwarning("Nessun testo",
                                   "Nella cartella revisione/ non c'e' nessun testo: esegui prima il punto 1.")
            return
        inesistenti = self._percorsi_inesistenti()
        if inesistenti:
            messagebox.showwarning(
                "File non trovati",
                "Questi file indicati non esistono:\n\n" + "\n".join(inesistenti) +
                "\n\nCorreggi i percorsi con 'Sfoglia...' (o svuota i campi).")
            return
        mancanti = [nome for nome, variabile in (("consegna", self.var_consegna),
                                                 ("griglia", self.var_griglia))
                    if not variabile.get().strip()]
        if mancanti and not messagebox.askyesno(
                "Senza " + " e ".join(mancanti),
                "Non hai indicato " + " e ".join(mancanti)
                + ": il feedback dell'IA sara' generico.\nContinuare comunque?"):
            return
        classe = self.var_classe.get().strip() or None
        elenco = self.var_elenco.get().strip() or None
        consegna = self.var_consegna.get().strip() or None
        griglia = self.var_griglia.get().strip() or None
        istruzioni = self.var_istruzioni.get().strip() or None
        proponi_voto = bool(self.var_proponi_voto.get())

        def azione():
            messaggi = []
            esito = lotto.elabora_lotto(prove, classe=classe, elenco=elenco, uscita=uscita,
                                        conferma_revisione=True, consegna=consegna, griglia=griglia,
                                        proponi_voto=proponi_voto, istruzioni=istruzioni,
                                        log=messaggi.append)
            return esito, messaggi

        self._in_background(azione, self._dopo_passo2, "Creazione del file per l'IA...")

    def _dopo_passo2(self, esito):
        risultato, _messaggi = esito
        if risultato["incluse"] == 0:
            messagebox.showwarning("Nessuna prova inclusa",
                                   "Nessuna prova e' stata inclusa: controlla i file in revisione/.")
            return
        self._aggiorna_tabella()
        self._salva_impostazioni()
        self._aggiorna_stato_bundle()
        escluse = len(risultato["escluse"])
        self._stato(f"File per l'IA pronto: {risultato['incluse']} prove incluse"
                    + (f", {escluse} escluse" if escluse else "")
                    + ". Aprilo o copialo e incollalo nella chat IA.")

    def _passo3(self):
        testo = self.txt_risposta.get("1.0", "end-1c").strip()
        if not testo:
            messagebox.showwarning(
                "Risposta mancante",
                "Incolla la risposta dell'IA nel riquadro qui sopra (oppure usa 'Carica risposta da file...').")
            return
        if len(testo.encode("utf-8")) > trascodifica.MAX_DIMENSIONE_RISPOSTA:
            messagebox.showwarning(
                "Risposta troppo grande",
                "La risposta supera il limite di 2 MB: riducila o dividila in piu' parti.")
            return
        uscita = self._uscita()
        if not _esiste(uscita / lotto.FILE_MAPPA):
            messagebox.showwarning("Manca la mappa", "Esegui prima il punto 1) 'Anonimizza le prove'.")
            return
        problema = self._problema_cartella_uscita()
        if problema:
            messagebox.showwarning("Cartella di uscita non valida", problema)
            return
        file_risposta = uscita / lotto.FILE_RISPOSTA

        def azione():
            uscita.mkdir(parents=True, exist_ok=True)
            scrivi_testo_sicuro(file_risposta, testo + "\n")
            return trascodifica.esegui_trascodifica(file_risposta, lotto=uscita)

        self._in_background(azione, self._dopo_passo3, "Creazione della tabella finale...")

    def _dopo_passo3(self, risultato):
        self._salva_impostazioni()
        testo_esito = (f"Ultima tabella: {len(risultato['mappa'])} prove - {risultato['esiti']} esiti letti"
                       f" - {len(risultato['mancanti'])} senza esito.")
        avviso = risultato.get("avviso_voto", "")
        if avviso:
            testo_esito += " Proposta di voto mancante nella risposta."
        if risultato.get("conservati"):
            testo_esito += f" - {risultato['conservati']} valori docente conservati."
        if risultato.get("feedback_conservati"):
            testo_esito += f" - {risultato['feedback_conservati']} feedback personalizzati conservati."
        self.lbl_esito.configure(text=testo_esito)
        self._aggiorna_stepper()
        self._stato(f"Tabella finale pronta: {Path(risultato['uscita']).name} "
                    "(apri con Excel e compila voto_docente, decisione_docente, note_docente).")
        if avviso:
            messagebox.showwarning("Proposta di voto mancante", avviso)
            self._prepara_richiesta_voto()
        if risultato.get("risposta_troncata"):
            messagebox.showwarning(
                "Risposta troppo grande",
                "La risposta supera il limite di 2 MB: e' stata letta solo la prima parte.\n"
                "Dividi le prove in piu' lotti o accorcia la risposta.")
            self.lbl_esito.configure(text=self.lbl_esito.cget("text")
                                     + " - risposta troncata (oltre 2 MB).")
        if risultato["sconosciute"]:
            messagebox.showinfo(
                "Codici sconosciuti ignorati",
                "La risposta conteneva codici non presenti in mappa: "
                + ", ".join(risultato["sconosciute"]))
        if risultato.get("duplicati"):
            messagebox.showwarning(
                "Codici ripetuti nella risposta",
                "La risposta conteneva piu' volte gli stessi codici: "
                + ", ".join(risultato["duplicati"])
                + ".\nPer ognuno e' stata usata solo l'ultima riga: controlla la tabella.")
        if risultato.get("voti_fuori"):
            messagebox.showwarning(
                "Voti fuori scala ignorati",
                "La risposta conteneva voti non compresi tra 0 e 10 per i codici: "
                + ", ".join(risultato["voti_fuori"])
                + ".\nIl campo voto_proposto_ia e' stato lasciato vuoto per essi.")

    def _esporta_feedback(self):
        tabella = self._tabella()
        if not tabella.exists():
            messagebox.showinfo("Tabella mancante", "Premi prima '3) Crea la tabella finale'.")
            return

        def azione():
            return trascodifica.esporta_feedback(tabella)

        self._in_background(azione, self._dopo_esporta_feedback, "Creazione schede feedback...")

    def _dopo_esporta_feedback(self, esito):
        rimossi = esito.get("rimossi", 0)
        nota = f" ({rimossi} schede di studenti non piu' in tabella rimosse)" if rimossi else ""
        if not esito["creati"]:
            self.lbl_esito.configure(
                text="Schede feedback: nessun feedback_finale compilato nella tabella." + nota)
            self._stato("Nessuna scheda creata: compila la colonna feedback_finale nella tabella."
                        f"{nota}.")
            return
        self.lbl_esito.configure(
            text=(f"Schede feedback: {esito['creati']} in {esito['cartella'].name} "
                  f"(testo, HTML e indice.html).{nota}"))
        self._stato(f"Schede feedback create: {esito['creati']} in {esito['cartella'].name} "
                    f"(testo, HTML e indice.html).{nota}")

    def _prepara_richiesta_voto(self):
        """Crea un messaggio pronto per chiedere di nuovo all'IA le due colonne del voto."""
        bundle = self._bundle()
        if not bundle.exists():
            return
        try:
            contenuto = leggi_testo_limitato(bundle, lotto.MAX_TESTO_BUNDLE, "file per l'IA")
        except (OSError, RuntimeError):
            return
        richiesta = (
            "La tua risposta non conteneva le due colonne richieste (voto_proposto e motivazione_voto).\n"
            "Rileggi il contenuto qui sotto e restituisci SOLO la tabella CSV con questa intestazione, "
            "una riga per prova, senza altro testo:\n"
            "codice;errori;omissioni;punti_di_forza;feedback_proposto;incertezza;"
            "voto_proposto;motivazione_voto\n\n" + contenuto)
        percorso = self._uscita() / FILE_RICHIESTA_VOTO
        try:
            scrivi_testo_sicuro(percorso, richiesta)
        except OSError:
            return
        self._stato(f"Messaggio per l'IA pronto in {percorso.name}.")
        if messagebox.askyesno(
                "Chiedere di nuovo il voto all'IA?",
                "Copiare negli appunti il messaggio da incollare nella chat IA per ottenere "
                "voto_proposto e motivazione_voto?"):
            self.clipboard_clear()
            self.clipboard_append(richiesta)
            self.update_idletasks()
            self._stato("Messaggio copiato negli appunti: incollalo nella chat IA, poi ripeti il punto 3.")


def main():
    _abilita_dpi()
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
