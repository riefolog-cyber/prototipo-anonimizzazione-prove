#!/usr/bin/env python3
"""Test automatici dell'interfaccia grafica (tkinter) con finestra nascosta.

Esecuzione:  python -m unittest test_gui -v
Senza desktop/interfaccia i test vengono saltati automaticamente.
"""

import json
import os
import shutil
import tempfile
import unittest
from pathlib import Path
from unittest import mock

import comuni
import excel
import lotto
import profili
import trascodifica

try:
    import tkinter as tk
    from tkinter import messagebox
    _TK_OK = True
except Exception:  # noqa: BLE001 - tkinter puo' mancare in un ambiente senza desktop
    _TK_OK = False


def _cartella_prove(base):
    (base / "prove").mkdir(parents=True)
    (base / "prove" / "a.txt").write_text(
        "Nome: Mario Rossi\nClasse: 4^B\nData: 12/12/2026\n\nTema: prova\nTesto di prova.\n",
        encoding="utf-8")
    (base / "prove" / "b.txt").write_text(
        "Nome: Giulia Bianchi\nClasse: 3^A\n\nTema: prova\nAltro testo di prova.\n",
        encoding="utf-8")
    (base / "classe.txt").write_text("Mario Rossi\nGiulia Bianchi\n", encoding="utf-8")
    (base / "consegna.txt").write_text("Scrivi un breve testo.", encoding="utf-8")
    (base / "griglia.txt").write_text("- Tesi chiara\n- Due argomenti\n", encoding="utf-8")


@unittest.skipUnless(_TK_OK, "tkinter non disponibile")
class TestGui(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        try:
            import gui_lotto
        except Exception as errore:  # la GUI puo' non essere importabile
            raise unittest.SkipTest(f"gui non importabile: {errore}") from errore
        cls.gui = gui_lotto
        cls.tmp = Path(tempfile.mkdtemp(prefix="test-gui-"))
        _cartella_prove(cls.tmp)
        cls._salvati = (gui_lotto.BASE, gui_lotto.DEMO, gui_lotto.FILE_IMPOSTAZIONI,
                        {nome: getattr(messagebox, nome)
                         for nome in ("showwarning", "showerror", "showinfo", "askyesno")})
        gui_lotto.BASE = cls.tmp
        gui_lotto.DEMO = cls.tmp / "demo"
        gui_lotto.FILE_IMPOSTAZIONI = "impostazioni_gui_test.json"
        for nome in ("showwarning", "showerror", "showinfo"):
            setattr(messagebox, nome, lambda *_a, **_k: None)
        messagebox.askyesno = lambda *_a, **_k: True

    @classmethod
    def tearDownClass(cls):
        cls.gui.BASE, cls.gui.DEMO, cls.gui.FILE_IMPOSTAZIONI, originali = cls._salvati
        for nome, funzione in originali.items():
            setattr(messagebox, nome, funzione)
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def _nuova_app(self):
        try:
            app = self.gui.App()
        except tk.TclError as errore:  # pragma: no cover
            self.skipTest(f"interfaccia non disponibile: {errore}")
        app.withdraw()
        app.update()
        def in_background(azione, dopo, _m=None, progresso=False):
            del progresso  # firma compatibile con App._in_background (chiamata per keyword)
            dopo(azione())

        app._in_background = in_background
        return app

    def test_flusso_completo(self):
        app = self._nuova_app()
        try:
            app.var_prove.set(str(self.tmp / "prove"))
            app.var_classe.set(str(self.tmp / "classe.txt"))
            app.var_uscita.set(str(self.tmp / "uscita"))
            app.var_consegna.set(str(self.tmp / "consegna.txt"))
            app.var_griglia.set(str(self.tmp / "griglia.txt"))
            app.var_istruzioni.set("")
            app.var_proponi_voto.set(True)
            app._passo1()
            self.assertEqual(len(app.tree.get_children()), 2)
            self.assertIn("\u2713", app._lbl_stepper["passo1"].cget("text"))
            app.var_conferma.set(True)
            app._passo1()
            self.assertFalse(app.var_conferma.get())
            app._aggiorna_tutto()
            self.assertEqual(app.lbl_conteggio.cget("text"), "2 prove")
            self.assertEqual(app.lbl_stato_pronte.cget("text"), "● Pronte: 2")
            self.assertEqual(app.lbl_stato_attenzione.cget("text"), "● Da controllare: 0")
            self.assertEqual(app.lbl_stato_escluse.cget("text"), "● Escluse: 0")
            self.assertIn("non ancora creato", app.lbl_bundle.cget("text"))
            # filtro cliccabile per stato
            app._filtra_per_stato("pronta")
            self.assertEqual(app._filtro_stato, "pronta")
            self.assertEqual(len(app.tree.get_children()), 2)
            self.assertEqual(app.lbl_conteggio.cget("text"), "2 di 2 prove")
            self.assertEqual(str(app.lbl_stato_pronte.cget("highlightbackground")).upper(),
                             self.gui.COLORI["ok"].upper())
            app._filtra_per_stato("esclusa")
            self.assertEqual(len(app.tree.get_children()), 0)
            self.assertEqual(app.lbl_conteggio.cget("text"), "0 di 2 prove")
            app._filtra_per_stato("esclusa")
            self.assertIsNone(app._filtro_stato)
            self.assertEqual(len(app.tree.get_children()), 2)
            self.assertEqual(app.lbl_conteggio.cget("text"), "2 prove")
            # correzione manuale dello studente dalla GUI
            app.tree.selection_set(app.tree.get_children()[0])
            app._selezione_cambiata()
            self.assertEqual(str(app.btn_studente.cget("state")), "normal")
            salva_ask = self.gui.simpledialog.askstring
            self.gui.simpledialog.askstring = lambda *_a, **_k: "Nome Corretto"
            try:
                app._correggi_studente()
            finally:
                self.gui.simpledialog.askstring = salva_ask
            nomi = [app.tree.item(i, "values")[1] for i in app.tree.get_children()]
            self.assertIn("Nome Corretto", nomi)
            app.var_conferma.set(True)
            app._aggiorna_pulsanti()
            app._passo2()
            self.assertTrue((self.tmp / "uscita" / lotto.FILE_BUNDLE).exists())
            self.assertIn("include la proposta di voto", app.lbl_bundle.cget("text"))
            self.assertIn("\u2713", app._lbl_stepper["passo2"].cget("text"))

            mappa = lotto.leggi_mappa(self.tmp / "uscita" / lotto.FILE_MAPPA)
            righe = [("codice;errori;omissioni;punti_di_forza;feedback_proposto;incertezza;"
                      "voto_proposto;motivazione_voto")]
            righe.extend(
                f"{riga['codice']};nessuno;nessuna;punti;feedback;media;6,5;motivo"
                for riga in mappa.values()
            )
            app.txt_risposta.delete("1.0", "end")
            app.txt_risposta.insert("1.0", "\n".join(righe))
            app._salva_risposta()
            salvata = (self.tmp / "uscita" / lotto.FILE_RISPOSTA).read_text(encoding="utf-8")
            self.assertIn("voto_proposto", salvata)
            app.txt_risposta.delete("1.0", "end")
            app.txt_risposta.insert("1.0", "\n".join(righe))
            app._passo3()
            self.assertTrue((self.tmp / "uscita" / lotto.FILE_VALUTAZIONI).exists())
            self.assertTrue((self.tmp / "uscita" / comuni.FILE_VALUTAZIONI_XLSX).exists())
            self.assertIn("\u2713", app._lbl_stepper["passo3"].cget("text"))
            self.assertIn("\u2713", app._lbl_stepper["passo3"].cget("text"))
            self.assertIn("2 esiti letti", app.lbl_esito.cget("text"))
            app._anteprima_tabella()
            app.update()
            anteprime = [w for w in app.winfo_children()
                         if isinstance(w, self.gui.FinestraTabella)]
            self.assertEqual(len(anteprime), 1)
            self.assertIn(lotto.FILE_VALUTAZIONI, anteprime[0].title())
            self.assertEqual(len(anteprime[0].tree.get_children()), 2)
            anteprime[0].destroy()
            app._esporta_feedback()
            feedback = self.tmp / "uscita" / comuni.CARTELLA_FEEDBACK
            self.assertEqual(len(list(feedback.glob("*.txt"))), 2)
            app._nuovo_lotto()
            self.assertEqual(len(app.tree.get_children()), 0)
        finally:
            app.destroy()

    def test_editor_modifica_e_cerca(self):
        app = self._nuova_app()
        try:
            percorso = self.tmp / "editor_test.txt"
            percorso.write_text("Prima riga di prova. Seconda prova.\n", encoding="utf-8")
            salvati = []
            editor = self.gui.EditorTesto(app, percorso, titolo="Revisione test",
                                         al_salvataggio=lambda: salvati.append(True))
            editor.withdraw()
            editor.update()
            self.assertEqual(editor.title(), "Revisione test")
            self.assertIn("parole", editor.lbl_conteggio.cget("text"))
            editor.testo.mark_set("insert", "1.5")
            editor._aggiorna_posizione()
            self.assertEqual(editor.lbl_posizione.cget("text"), "Riga 1, colonna 6")
            editor.var_cerca.set("prova")
            editor._cerca_programmata()
            self.assertEqual(editor.lbl_cerca.cget("text"), "1 di 2")
            editor._cerca(True)
            self.assertEqual(editor.lbl_cerca.cget("text"), "2 di 2")
            editor._cerca(True)
            self.assertEqual(editor.lbl_cerca.cget("text"), "1 di 2")
            editor._cerca(False)
            self.assertEqual(editor.lbl_cerca.cget("text"), "2 di 2")
            editor._cerca(False)
            self.assertEqual(editor.lbl_cerca.cget("text"), "1 di 2")
            # sostituzione: una occorrenza e poi tutte (con undo raggruppato)
            editor.var_sostituisci.set("esame")
            editor._sostituisci()
            self.assertIn("Prima riga di esame. Seconda prova.",
                          editor.testo.get("1.0", "end-1c"))
            editor._sostituisci(tutto=True)
            self.assertIn("Prima riga di esame. Seconda esame.",
                          editor.testo.get("1.0", "end-1c"))
            editor._annulla()
            self.assertIn("Prima riga di esame. Seconda prova.",
                          editor.testo.get("1.0", "end-1c"))
            editor.testo.insert("end", "Seconda riga.\n")
            editor.update()
            self.assertTrue(editor._modificato())
            self.assertEqual(editor.title(), "*Revisione test")
            editor.salva()
            editor.update()
            self.assertEqual(salvati, [True])
            self.assertIn("Seconda riga.", percorso.read_text(encoding="utf-8"))
            self.assertEqual(editor.title(), "Revisione test")
            editor.destroy()
        finally:
            app.destroy()

    def test_editor_annulla_e_ripeti(self):
        app = self._nuova_app()
        try:
            percorso = self.tmp / "editor_undo.txt"
            percorso.write_text("Prima riga\n", encoding="utf-8")
            editor = self.gui.EditorTesto(app, percorso, titolo="Undo test")
            editor.withdraw()
            editor.update()
            editor.testo.insert("end", "Aggiunta\n")
            editor.update()
            self.assertTrue(editor._modificato())
            editor._annulla()
            editor.update()
            self.assertNotIn("Aggiunta", editor.testo.get("1.0", "end-1c"))
            editor._ripeti()
            editor.update()
            self.assertIn("Aggiunta", editor.testo.get("1.0", "end-1c"))
            editor.destroy()
        finally:
            app.destroy()

    def test_editor_file_troppo_grande_non_sovrascritto(self):
        app = self._nuova_app()
        originale = self.gui.estrai_testo.MAX_TESTO_FILE
        try:
            percorso = self.tmp / "editor_grande.txt"
            percorso.write_text("contenuto originale\n", encoding="utf-8")
            self.gui.estrai_testo.MAX_TESTO_FILE = 5
            editor = self.gui.EditorTesto(app, percorso, titolo="Grande")
            editor.withdraw()
            editor.update()
            self.assertIn("Lettura non riuscita", editor.etichetta_stato.cget("text"))
            editor.salva()
            self.assertEqual(percorso.read_text(encoding="utf-8"), "contenuto originale\n")
            editor.destroy()
        finally:
            self.gui.estrai_testo.MAX_TESTO_FILE = originale
            app.destroy()

    def test_anteprima_ricarica(self):
        app = self._nuova_app()
        try:
            percorso = self.tmp / "anteprima_ricarica.txt"
            percorso.write_text("prima versione\n", encoding="utf-8")
            anteprima = self.gui.AnteprimaTesto(app, percorso)
            anteprima.withdraw()
            anteprima.update()
            self.assertIn("prima versione", anteprima.testo.get("1.0", "end-1c"))
            percorso.write_text("seconda versione\n", encoding="utf-8")
            anteprima._ricarica()
            self.assertIn("seconda versione", anteprima.testo.get("1.0", "end-1c"))
            self.assertIn("ricaricato", anteprima.etichetta_stato.cget("text"))
            anteprima.destroy()
        finally:
            app.destroy()

    def test_editor_avviso_modifica_esterna(self):
        app = self._nuova_app()
        try:
            percorso = self.tmp / "esterno.txt"
            percorso.write_text("originale\n", encoding="utf-8")
            editor = self.gui.EditorTesto(app, percorso, titolo="Revisione esterna")
            editor.withdraw()
            editor.update()
            percorso.write_text("modificato da altro programma\n", encoding="utf-8")
            editor.testo.insert("end", "aggiunta locale\n")
            originale_ask = messagebox.askyesno
            domande = []
            messagebox.askyesno = lambda *_a, **_k: (domande.append(_a), False)[1]
            try:
                editor.salva()
            finally:
                messagebox.askyesno = originale_ask
            self.assertTrue(domande)
            self.assertEqual(percorso.read_text(encoding="utf-8"),
                             "modificato da altro programma\n")
            self.assertIn("cambiato su disco", editor.etichetta_stato.cget("text"))
            messagebox.askyesno = lambda *_a, **_k: True
            try:
                editor.salva()
            finally:
                messagebox.askyesno = originale_ask
            self.assertIn("aggiunta locale", percorso.read_text(encoding="utf-8"))
            editor.destroy()
        finally:
            app.destroy()

    def test_guida_strumenti(self):
        app = self._nuova_app()
        try:
            chiamate = []
            originale = messagebox.showinfo
            messagebox.showinfo = lambda *a, **k: chiamate.append((a, k))
            try:
                app._mostra_guida_strumenti()
            finally:
                messagebox.showinfo = originale
            self.assertTrue(chiamate)
            titolo = chiamate[0][0][0]
            testo = " ".join(str(argomento) for argomento in chiamate[0][0])
            self.assertEqual(titolo, "Strumenti OCR e PDF")
            self.assertIn("Tesseract", testo)
            self.assertIn("Poppler", testo)
        finally:
            app.destroy()

    def test_editor_unico_per_file(self):
        app = self._nuova_app()
        try:
            percorso = self.tmp / "unico.txt"
            percorso.write_text("Testo di prova.\n", encoding="utf-8")
            app._apri_editor(percorso, titolo="Revisione test")
            app.update()
            finestre = [w for w in app.winfo_children()
                        if isinstance(w, self.gui.EditorTesto)]
            self.assertEqual(len(finestre), 1)
            primo = finestre[0]
            alias = percorso.parent / "." / percorso.name
            app._apri_editor(alias, titolo="Revisione test")
            app.update()
            finestre = [w for w in app.winfo_children()
                        if isinstance(w, self.gui.EditorTesto)]
            self.assertEqual(finestre, [primo])
            self.assertEqual(len(app._editori), 1)
            primo.destroy()
            app.update()
            self.assertEqual(app._editori, {})
            app._apri_editor(percorso, titolo="Revisione test")
            app.update()
            finestre = [w for w in app.winfo_children()
                        if isinstance(w, self.gui.EditorTesto)]
            self.assertEqual(len(finestre), 1)
            self.assertIsNot(finestre[0], primo)
            self.assertTrue(finestre[0].winfo_exists())
            finestre[0].destroy()
            app.update()
            self.assertEqual(app._editori, {})
        finally:
            app.destroy()

    def test_profilo_e_preferenze(self):
        profili.crea_profilo(self.tmp, "Profilo Test", consegna="Scrivi X",
                             griglia="Criteri", istruzioni="Tono")
        app = self._nuova_app()
        try:
            self.assertIn("Profilo Test", app.cmb_profilo.cget("values"))
            app.var_profilo.set("Profilo Test")
            app._carica_profilo()
            self.assertEqual(Path(app.var_griglia.get()).parent.name, "Profilo Test")
            self.assertEqual(Path(app.var_istruzioni.get()).parent.name, "Profilo Test")
            app._salva_impostazioni()
            salvate = (self.gui.BASE / self.gui.FILE_IMPOSTAZIONI).read_text(encoding="utf-8")
            self.assertIn("Profilo Test", salvate)
        finally:
            app.destroy()

    def test_diagnostica(self):
        app = self._nuova_app()
        try:
            app._mostra_diagnostica()
            app.update()
            finestre = [w for w in app.winfo_children() if isinstance(w, tk.Toplevel)]
            self.assertTrue(finestre)
            testo = finestre[-1].testo.get("1.0", "end-1c")
            self.assertIn("Prove anonimizzate v", testo)
            self.assertIn("Strumenti:", testo)
            self.assertIn("Stato della cartella di uscita:", testo)
            finestre[-1].destroy()
        finally:
            app.destroy()

    def test_impostazioni_vecchie_scartate(self):
        sparita = self.tmp / "cartella_sparita"
        self.assertFalse(sparita.exists())
        dati = {
            "prove": str(self.tmp / "prove"),
            "classe": str(sparita / "classe.txt"),
            "uscita": str(sparita / "uscita"),
            "consegna": str(sparita / "consegna.txt"),
            "profilo": "Profilo Che Non Esiste",
            "proponi_voto": "false",
        }
        (self.gui.BASE / self.gui.FILE_IMPOSTAZIONI).write_text(json.dumps(dati), encoding="utf-8")
        avvisi = []
        originale = messagebox.showwarning
        messagebox.showwarning = lambda *argomenti, **_opzioni: avvisi.append(
            " ".join(str(argomento) for argomento in argomenti))
        try:
            app = self._nuova_app()
            try:
                testo = " ".join(avvisi)
                self.assertIn("Impostazioni non piu' valide", testo)
                self.assertIn("Percorso salvato non trovato", testo)
                self.assertEqual(app.var_prove.get(), str(self.tmp / "prove"))
                self.assertNotIn("cartella_sparita", app.var_classe.get())
                self.assertNotIn("cartella_sparita", app.var_uscita.get())
                self.assertNotIn("cartella_sparita", app.var_consegna.get())
                self.assertEqual(app.var_profilo.get(), "")
                self.assertTrue(app.var_proponi_voto.get())
            finally:
                app.destroy()
        finally:
            messagebox.showwarning = originale
            (self.gui.BASE / self.gui.FILE_IMPOSTAZIONI).unlink(missing_ok=True)

    def test_percorsi_inesistenti_bloccano_i_passi(self):
        app = self._nuova_app()
        avvisi = []
        originale = messagebox.showwarning
        messagebox.showwarning = lambda *_a, **_k: avvisi.append(_a)
        try:
            app.var_prove.set(str(self.tmp / "prove"))
            app.var_uscita.set(str(self.tmp / "uscita"))
            app.var_classe.set(str(self.tmp / "classe_sparita.txt"))
            app._passo1()
            app._passo2()
            self.assertTrue(avvisi)
            self.assertIn("non esistono", " ".join(str(a) for a in avvisi))
            self.assertFalse((self.tmp / "uscita" / lotto.FILE_MAPPA).exists())
        finally:
            messagebox.showwarning = originale
            app.destroy()

    def test_controllo_nomi_nel_bundle(self):
        """Controllo di fuga: il file per l'IA non deve contenere nomi della classe."""
        app = self._nuova_app()
        try:
            app.var_prove.set(str(self.tmp / "prove"))
            app.var_classe.set(str(self.tmp / "classe.txt"))
            app.var_uscita.set(str(self.tmp / "uscita-nomi"))
            app.var_consegna.set(str(self.tmp / "consegna.txt"))
            app.var_griglia.set(str(self.tmp / "griglia.txt"))
            app.var_istruzioni.set("")
            app._passo1()
            app.var_conferma.set(True)
            app._aggiorna_pulsanti()
            app._passo2()
            self.assertEqual(app._nomi_nel_bundle(), [])
            bundle = self.tmp / "uscita-nomi" / lotto.FILE_BUNDLE
            bundle.write_text(bundle.read_text(encoding="utf-8") + "\nMario Rossi\n",
                              encoding="utf-8")
            self.assertEqual(app._nomi_nel_bundle(), ["Mario Rossi"])
            domande = []
            originale = messagebox.askyesno
            messagebox.askyesno = lambda *argomenti, **_opzioni: (domande.append(argomenti), False)[1]
            try:
                self.assertFalse(app._conferma_nomi_nel_bundle("Aprire comunque?"))
            finally:
                messagebox.askyesno = originale
            self.assertTrue(domande)
            self.assertIn("Mario Rossi", " ".join(str(argomento) for argomento in domande[0]))
        finally:
            app.destroy()

    def test_fine_lavoro_senza_console(self):
        """Senza console (pythonw) la gestione dell'errore non deve andare in errore."""
        import sys
        app = self._nuova_app()
        stdout, stderr = sys.stdout, sys.stderr
        try:
            sys.stdout = sys.stderr = None
            app._fine_lavoro(lambda _esito: None, None, RuntimeError("guasto di prova"),
                             "Traceback di prova")
            self.assertEqual(app.lbl_stato.cget("text"), "Operazione non riuscita")
            self.assertFalse(app._occupato)
        finally:
            sys.stdout, sys.stderr = stdout, stderr
            app.destroy()

    def test_cache_pulsanti_secondari(self):
        app = self._nuova_app()
        try:
            pulsanti = app._pulsanti_secondari()
            self.assertTrue(pulsanti)
            self.assertEqual(app._pulsanti_secondari(), pulsanti)
            self.assertIsNotNone(app._cache_pulsanti_secondari)
            vittima = pulsanti[-1]
            vittima.destroy()
            rimasti = app._pulsanti_secondari()
            self.assertNotIn(vittima, rimasti)
            self.assertEqual(len(rimasti), len(pulsanti) - 1)
        finally:
            app.destroy()

    def test_chip_non_riconfigurati_se_invariati(self):
        app = self._nuova_app()
        try:
            self.assertIsNotNone(app._stato_chip)
            with mock.patch.object(app.chip_ocr, "configure",
                                   wraps=app.chip_ocr.configure) as configura:
                app._aggiorna_chip()
                configura.assert_not_called()
            reale = self.gui.estrai_testo.strumenti_disponibili()
            invertito = {"ocr": not reale["ocr"], "pdf": not reale["pdf"]}
            with (mock.patch.object(self.gui.estrai_testo, "strumenti_disponibili",
                                    return_value=invertito),
                  mock.patch.object(app.chip_ocr, "configure",
                                    wraps=app.chip_ocr.configure) as configura):
                app._aggiorna_chip()
                self.assertEqual(configura.call_count, 1)
                app._aggiorna_chip()
                self.assertEqual(configura.call_count, 1)
        finally:
            app.destroy()

    def test_bundle_contiene_voto(self):
        """_bundle_contiene_voto: None se il file manca, True/False in base all'intestazione."""
        cartella = self.tmp / "bundle-voce"
        cartella.mkdir(exist_ok=True)
        percorso = cartella / "b.md"
        self.assertIsNone(self.gui.App._bundle_contiene_voto(percorso))
        percorso.write_text("codice;incertezza;voto_proposto;motivazione_voto\n", encoding="utf-8")
        self.assertTrue(self.gui.App._bundle_contiene_voto(percorso))
        percorso.write_text("codice;errori;omissioni\n", encoding="utf-8")
        self.assertFalse(self.gui.App._bundle_contiene_voto(percorso))

    def test_riepilogo_tabella(self):
        """F5: il riepilogo conta le righe e quante hanno il voto del docente compilato."""
        uscita = self.tmp / "uscita-riepilogo"
        uscita.mkdir(exist_ok=True)
        comuni.scrivi_righe_csv(
            uscita / lotto.FILE_VALUTAZIONI, ["codice", "studente", "voto_docente"],
            [{"codice": "ABCDE", "studente": "Mario Rossi", "voto_docente": "7"},
             {"codice": "FGHIJ", "studente": "Giulia Bianchi", "voto_docente": ""}])
        app = self._nuova_app()
        try:
            app.var_uscita.set(str(uscita))
            app._riepiloga_tabella()
            self.assertEqual(app.lbl_stato.cget("text"),
                             "Tabella: 2 righe, 1 con voto del docente compilato. - "
                             "1 con voto ma senza decisione.")
        finally:
            app.destroy()

    def test_esporta_registro_voti_gui(self):
        uscita = self.tmp / "uscita-registro-gui"
        uscita.mkdir(exist_ok=True)
        comuni.scrivi_righe_csv(
            uscita / lotto.FILE_VALUTAZIONI,
            ["codice", "studente", "voto_docente", "decisione_docente"],
            [{"codice": "ABCDE", "studente": "Mario Rossi", "voto_docente": "7",
              "decisione_docente": "CONFERMO"}])
        app = self._nuova_app()
        try:
            app.var_uscita.set(str(uscita))
            with (mock.patch.object(messagebox, "askyesnocancel", return_value=True),
                  mock.patch.object(messagebox, "askyesno", return_value=False)):
                app._esporta_registro_voti()
            self.assertTrue((uscita / comuni.FILE_REGISTRO).exists())
            self.assertIn("Registro voti (1 righe)", app.lbl_stato.cget("text"))
            with (mock.patch.object(messagebox, "askyesnocancel", return_value=None),
                  mock.patch.object(messagebox, "askyesno", return_value=False)):
                app._esporta_registro_voti()
            self.assertFalse((uscita / comuni.FILE_REGISTRO_ANONIMO).exists())
        finally:
            app.destroy()

    def test_controllo_dati_residui_nel_bundle(self):
        app = self._nuova_app()
        try:
            uscita = self.tmp / "uscita-residui"
            uscita.mkdir(exist_ok=True)
            app.var_uscita.set(str(uscita))
            app.var_classe.set("")
            (uscita / lotto.FILE_BUNDLE).write_text(
                "Contatta mario.rossi@esempio.it\n", encoding="utf-8")
            domande = []
            originale = messagebox.askyesno
            messagebox.askyesno = lambda *argomenti, **_opzioni: (
                domande.append(argomenti), False)[1]
            try:
                self.assertFalse(app._conferma_nomi_nel_bundle("Copiare?"))
            finally:
                messagebox.askyesno = originale
            self.assertTrue(domande)
            messaggio = " ".join(str(argomento) for argomento in domande[0])
            self.assertIn("mario.rossi@esempio.it", messaggio)
            self.assertIn("EMAIL", messaggio)
        finally:
            app.destroy()

    def test_riepilogo_tabella_dettagliato(self):
        """Il riepilogo della tabella riporta anche decisioni, note, feedback e voti non validi."""
        uscita = self.tmp / "uscita-riepilogo-dettagli"
        uscita.mkdir(exist_ok=True)
        comuni.scrivi_righe_csv(
            uscita / lotto.FILE_VALUTAZIONI,
            ["codice", "studente", "voto_docente", "decisione_docente",
             "note_docente", "feedback_finale"],
            [{"codice": "ABCDE", "studente": "Mario Rossi", "voto_docente": "sette",
              "decisione_docente": "MODIFICO", "note_docente": "da rivedere",
              "feedback_finale": "Bravo."}])
        app = self._nuova_app()
        try:
            app.var_uscita.set(str(uscita))
            app._riepiloga_tabella()
            self.assertEqual(
                app.lbl_stato.cget("text"),
                "Tabella: 1 righe, 1 con voto del docente compilato. - "
                "1 con decisione, 1 con note, 1 con feedback, 1 voti non numerici.")
        finally:
            app.destroy()

    def test_ripristina_backup_tabella_gui(self):
        uscita = self.tmp / "uscita-ripristino"
        cartella_backup = uscita / comuni.CARTELLA_BACKUP
        cartella_backup.mkdir(parents=True)
        tabella = uscita / lotto.FILE_VALUTAZIONI
        comuni.scrivi_righe_csv(
            tabella, ["codice", "studente", "voto_docente"],
            [{"codice": "ABCDE", "studente": "Mario Rossi", "voto_docente": "8"}])
        backup = cartella_backup / f"{trascodifica.PREFISSO_BACKUP_TABELLA}20260101-000000-000000.csv"
        comuni.scrivi_righe_csv(
            backup, ["codice", "studente", "voto_docente"],
            [{"codice": "ABCDE", "studente": "Mario Rossi", "voto_docente": "6"}])
        app = self._nuova_app()
        try:
            app.var_uscita.set(str(uscita))
            finestra = self.gui.FinestraBackup(app, uscita, al_ripristino=app._dopo_ripristino_backup)
            finestra.withdraw()
            finestra.update()
            try:
                self.assertEqual(len(finestra.tree.get_children()), 1)
                self.assertIn("Backup disponibili: 1", finestra.lbl_conteggio.cget("text"))
                self.assertIn("Tabella: 1 righe", finestra.testo.get("1.0", "end-1c"))
                with mock.patch.object(self.gui, "FinestraDiff") as diff:
                    finestra._confronta()
                diff.assert_called_once()
                argomenti = diff.call_args.args
                self.assertIn(";6;", argomenti[1])
                self.assertIn(";8;", argomenti[2])
                finestra._ripristina()
            finally:
                if finestra.winfo_exists():
                    finestra.destroy()
            self.assertEqual(comuni.leggi_righe_csv(tabella)[0]["voto_docente"], "6")
            self.assertIn("Tabella ripristinata da backup:", app.lbl_esito.cget("text"))
            self.assertIn("Tabella ripristinata dal backup",
                          app.lbl_stato.cget("text"))
            copie = trascodifica.elenco_backup_tabella(uscita)
            self.assertEqual(len(copie), 2)
            self.assertTrue(any(
                riga["voto_docente"] == "8"
                for copia in copie for riga in comuni.leggi_righe_csv(copia)))
        finally:
            app.destroy()

    def test_zoom_editor(self):
        app = self._nuova_app()
        try:
            percorso = self.tmp / "zoom.txt"
            percorso.write_text("Testo da ingrandire.\n", encoding="utf-8")
            editor = self.gui.EditorTesto(app, percorso, titolo="Zoom")
            editor.withdraw()
            editor.update()
            iniziale = editor.testo.cget("font")
            editor._cambia_zoom(+3)
            ingrandito = editor.testo.cget("font")
            self.assertNotEqual(ingrandito, iniziale)
            editor._cambia_zoom(-1)
            self.assertNotEqual(editor.testo.cget("font"), ingrandito)
            editor._cambia_zoom(0, assoluto=True)
            self.assertEqual(editor.testo.cget("font"), iniziale)
            editor.destroy()
        finally:
            app.destroy()

    def test_finestra_statistiche(self):
        app = self._nuova_app()
        try:
            uscita = self.tmp / "uscita-statistiche"
            app.var_prove.set(str(self.tmp / "prove"))
            app.var_classe.set(str(self.tmp / "classe.txt"))
            app.var_uscita.set(str(uscita))
            app.var_consegna.set("")
            app.var_griglia.set("")
            app.var_istruzioni.set("")
            app.var_elenco.set("")
            app._passo1()
            finestra = self.gui.FinestraStatistiche(app, uscita)
            finestra.withdraw()
            finestra.update()
            try:
                self.assertIn("Prove in mappa: 2", finestra.lbl_riepilogo.cget("text"))
                self.assertTrue(finestra.canvas_stati.find_all())
                self.assertTrue(finestra.canvas_voti.find_all())
                comuni.scrivi_righe_csv(
                    uscita / lotto.FILE_VALUTAZIONI,
                    ["codice", "studente", "voto_docente", "voto_proposto_ia"],
                    [{"codice": "ABCDE", "studente": "Mario Rossi",
                      "voto_docente": "7", "voto_proposto_ia": "6,5"}])
                finestra._aggiorna()
                testo = finestra.lbl_riepilogo.cget("text")
                self.assertIn("Voti del docente: 1 validi", testo)
                self.assertIn("0 confermate, 1 modificate", testo)
            finally:
                finestra.destroy()
        finally:
            app.destroy()

    def test_colonna_voto_elenco(self):
        app = self._nuova_app()
        try:
            uscita = self.tmp / "uscita-voti-elenco"
            app.var_prove.set(str(self.tmp / "prove"))
            app.var_classe.set(str(self.tmp / "classe.txt"))
            app.var_uscita.set(str(uscita))
            app.var_consegna.set("")
            app.var_griglia.set("")
            app.var_istruzioni.set("")
            app.var_elenco.set("")
            app._passo1()
            mappa = lotto.leggi_mappa(uscita / lotto.FILE_MAPPA)
            codice = next(r["codice"] for r in mappa.values() if r["studente"] == "Mario Rossi")
            comuni.scrivi_righe_csv(
                uscita / lotto.FILE_VALUTAZIONI, ["codice", "studente", "voto_docente"],
                [{"codice": codice, "studente": "Mario Rossi", "voto_docente": "8"}])
            app._aggiorna_tabella()
            voti = {app.tree.item(i, "values")[0]: app.tree.item(i, "values")[4]
                    for i in app.tree.get_children()}
            self.assertEqual(voti[codice], "8")
            app._ordina_per("voto")
            self.assertEqual(len(app.tree.get_children()), 2)
            self.assertEqual(app.tree.heading("voto", "text"), "Voto docente \u25b2")
        finally:
            app.destroy()

    def test_verifica_bundle(self):
        app = self._nuova_app()
        try:
            uscita = self.tmp / "uscita-verifica"
            uscita.mkdir(exist_ok=True)
            app.var_uscita.set(str(uscita))
            app.var_classe.set(str(self.tmp / "classe.txt"))
            (uscita / lotto.FILE_BUNDLE).write_text(
                "Testo con Mario Rossi e contatti mario.rossi@esempio.it\n", encoding="utf-8")
            with mock.patch.object(self.gui, "AnteprimaTesto") as anteprima:
                app._verifica_bundle()
            contenuto = anteprima.call_args.kwargs["contenuto"]
            self.assertIn("Mario Rossi", contenuto)
            self.assertIn("EMAIL", contenuto)
            self.assertIn("mario.rossi@esempio.it", contenuto)
        finally:
            app.destroy()

    def test_finestra_tabella_filtro_e_dettaglio(self):
        uscita = self.tmp / "uscita-vista-tabella"
        uscita.mkdir(exist_ok=True)
        tabella = uscita / lotto.FILE_VALUTAZIONI
        comuni.scrivi_righe_csv(
            tabella, trascodifica.CAMPI_TABELLA,
            [{"codice": "ABCDE", "studente": "Mario Rossi", "voto_docente": "7",
              "decisione_docente": "CONFERMO", "feedback_finale": "Bravo."},
             {"codice": "FGHIJ", "studente": "Giulia Bianchi", "voto_proposto_ia": "5,5"}])
        app = self._nuova_app()
        try:
            finestra = self.gui.FinestraTabella(app, tabella)
            finestra.withdraw()
            finestra.update()
            try:
                self.assertEqual(len(finestra.tree.get_children()), 2)
                valori = finestra.tree.item("0", "values")
                self.assertEqual(valori[0], "ABCDE")
                self.assertEqual(valori[5], "completa")
                self.assertEqual(finestra.tree.item("1", "values")[5], "da compilare")
                finestra.var_filtro.set("giulia")
                finestra._filtro_programmato()
                self.assertEqual(len(finestra.tree.get_children()), 1)
                self.assertIn("1 di 2 righe", finestra.lbl_riepilogo.cget("text"))
                finestra.var_filtro.set("")
                finestra._filtro_programmato()
                finestra.tree.selection_set("0")
                finestra._mostra_dettaglio()
                dettaglio = finestra.testo_dettaglio.get("1.0", "end-1c")
                self.assertIn("ABCDE - Mario Rossi", dettaglio)
                self.assertIn("Feedback finale:", dettaglio)
                self.assertIn("Bravo.", dettaglio)
            finally:
                finestra.destroy()
        finally:
            app.destroy()

    def test_capo_automatico_editor(self):
        app = self._nuova_app()
        try:
            percorso = self.tmp / "capo.txt"
            percorso.write_text("una riga molto lunga " * 20 + "\n", encoding="utf-8")
            editor = self.gui.EditorTesto(app, percorso, titolo="Capo")
            editor.withdraw()
            editor.update()
            self.assertEqual(str(editor.testo.cget("wrap")), "word")
            self.assertEqual(editor.scorri_orizzontale.winfo_manager(), "")
            editor.var_capo.set(False)
            editor._aggiorna_capo()
            self.assertEqual(str(editor.testo.cget("wrap")), "none")
            self.assertEqual(editor.scorri_orizzontale.winfo_manager(), "grid")
            editor.var_capo.set(True)
            editor._aggiorna_capo()
            self.assertEqual(str(editor.testo.cget("wrap")), "word")
            self.assertEqual(editor.scorri_orizzontale.winfo_manager(), "")
            editor.destroy()
        finally:
            app.destroy()

    def test_esporta_statistiche_html(self):
        uscita = self.tmp / "uscita-stat-html"
        uscita.mkdir(exist_ok=True)
        comuni.scrivi_righe_csv(
            uscita / lotto.FILE_VALUTAZIONI, ["codice", "studente", "voto_docente"],
            [{"codice": "ABCDE", "studente": "Mario Rossi", "voto_docente": "7"},
             {"codice": "FGHIJ", "studente": "Giulia Bianchi", "voto_docente": "7"}])
        app = self._nuova_app()
        try:
            finestra = self.gui.FinestraStatistiche(app, uscita)
            finestra.withdraw()
            finestra.update()
            try:
                finestra._esporta_html()
                percorso = uscita / lotto.FILE_STATISTICHE_HTML
                self.assertTrue(percorso.exists())
                contenuto = percorso.read_text(encoding="utf-8")
                self.assertIn("<h1>Statistiche del lotto</h1>", contenuto)
                self.assertIn("voto 7", contenuto)
                self.assertIn("#1F5A63", contenuto)
                self.assertNotIn("Mario Rossi", contenuto)  # il rapporto non contiene nomi
                self.assertIn(lotto.FILE_STATISTICHE_HTML, finestra.lbl_esito.cget("text"))
            finally:
                finestra.destroy()
        finally:
            app.destroy()

    def test_numeri_riga_editor(self):
        app = self._nuova_app()
        try:
            percorso = self.tmp / "numeri.txt"
            percorso.write_text("prima\nseconda\nterza\n", encoding="utf-8")
            editor = self.gui.EditorTesto(app, percorso, titolo="Numeri")
            editor.withdraw()
            editor.update()
            self.assertEqual(editor.numeri_riga.winfo_manager(), "")
            editor.var_capo.set(False)
            editor._aggiorna_capo()
            self.assertEqual(editor.numeri_riga.winfo_manager(), "grid")
            self.assertEqual(editor.numeri_riga.get("1.0", "end-1c").splitlines(),
                             ["1", "2", "3", "4"])
            editor.testo.insert("4.0", "quarta\n")
            editor._aggiorna_conteggio()
            self.assertEqual(editor.numeri_riga.get("1.0", "end-1c").splitlines(),
                             ["1", "2", "3", "4", "5"])
            editor.destroy()
        finally:
            app.destroy()

    def test_ripristina_mappa_da_backup_gui(self):
        uscita = self.tmp / "uscita-ripristino-mappa"
        cartella_backup = uscita / comuni.CARTELLA_BACKUP
        cartella_backup.mkdir(parents=True)
        mappa = uscita / lotto.FILE_MAPPA
        mappa.write_text(
            "codice;studente;file_originale;nota_abbinamento\nABCDE;Mario Rossi;a.txt;\n",
            encoding="utf-8")
        backup = cartella_backup / f"{lotto.FILE_MAPPA}.20260101_000000_000000.bak"
        backup.write_text(
            "codice;studente;file_originale;nota_abbinamento\nABCDE;Luigi Verdi;a.txt;\n",
            encoding="utf-8")
        app = self._nuova_app()
        try:
            app.var_uscita.set(str(uscita))
            finestra = self.gui.FinestraBackup(app, uscita,
                                               al_ripristino=app._dopo_ripristino_backup)
            finestra.withdraw()
            finestra.update()
            try:
                self.assertEqual(len(finestra.tree.get_children()), 1)
                self.assertIn("Luigi Verdi", finestra.testo.get("1.0", "end-1c"))
                finestra._ripristina()
            finally:
                if finestra.winfo_exists():
                    finestra.destroy()
            self.assertIn("Luigi Verdi", mappa.read_text(encoding="utf-8"))
            self.assertIn("Mappa ripristinata da backup:", app.lbl_esito.cget("text"))
        finally:
            app.destroy()

    def test_cartella_dentro_e_cartella_uscita(self):
        app = self._nuova_app()
        try:
            prove = self.tmp / "prove"
            app.var_prove.set(str(prove))
            app.var_uscita.set(str(prove / "uscita"))
            self.assertTrue(self.gui._cartella_dentro(prove / "uscita", prove))
            self.assertIn("dentro la cartella delle prove",
                          app._problema_cartella_uscita())
            app.var_uscita.set(str(self.tmp / "uscita"))
            self.assertEqual(app._problema_cartella_uscita(), "")
            self.assertFalse(self.gui._cartella_dentro(self.tmp / "uscita", prove))
        finally:
            app.destroy()

    def test_riepilogo_cartella_prove(self):
        solo_altri = self.tmp / "solo_non_supportati"
        solo_altri.mkdir()
        (solo_altri / "tabella.xlsx").write_text("x", encoding="utf-8")
        (solo_altri / "sottocartella").mkdir()
        avvisi = []
        originale = messagebox.showwarning
        messagebox.showwarning = lambda *argomenti, **_opzioni: avvisi.append(
            " ".join(str(argomento) for argomento in argomenti))
        app = self._nuova_app()
        try:
            app.var_prove.set(str(solo_altri))
            app._riepiloga_cartella_prove(avvisa=True)
            self.assertIn("Nessuna prova supportata", app.lbl_stato.cget("text"))
            dettaglio = " ".join(avvisi)
            self.assertIn(".xlsx", dettaglio)
            self.assertIn("sottocartelle", dettaglio)
            app.var_prove.set(str(self.tmp / "prove"))
            app._riepiloga_cartella_prove(avvisa=False)
            self.assertIn("2 file trovati (2 .txt)", app.lbl_stato.cget("text"))
        finally:
            messagebox.showwarning = originale
            app.destroy()

    def test_apri_solo_cartelle_e_formati_noti(self):
        app = self._nuova_app()
        note = []
        originale_info = messagebox.showinfo
        messagebox.showinfo = lambda *argomenti, **_opzioni: note.append(
            " ".join(str(argomento) for argomento in argomenti))
        try:
            eseguibile = self.tmp / "pericoloso.exe"
            eseguibile.write_text("x", encoding="utf-8")
            nota_md = self.tmp / "nota.MD"
            nota_md.write_text("x", encoding="utf-8")
            with mock.patch.object(self.gui.os, "startfile", create=True) as avvia:
                app._apri(eseguibile)
                avvia.assert_not_called()
                app._apri(self.tmp / "prove")
                avvia.assert_called_once()
                avvia.reset_mock()
                app._apri(nota_md)
                avvia.assert_called_once()
        finally:
            messagebox.showinfo = originale_info
            app.destroy()
        self.assertIn("Apertura non consentita", " ".join(note))
        self.assertIn("pericoloso.exe", " ".join(note))


    def test_diff_e_filtro_accenti(self):
        cartella = self.tmp / "diff_accenti"
        prove = cartella / "prove"
        prove.mkdir(parents=True)
        (prove / "a.txt").write_text("Nome: Niccolò Verdi\nTema: prova.\n", encoding="utf-8")
        classe = cartella / "classe.txt"
        classe.write_text("Niccolò Verdi\n", encoding="utf-8")
        uscita = cartella / "uscita"
        app = self._nuova_app()
        try:
            app.var_prove.set(str(prove))
            app.var_classe.set(str(classe))
            app.var_uscita.set(str(uscita))
            app.var_consegna.set("")
            app.var_griglia.set("")
            app.var_istruzioni.set("")
            app.var_elenco.set("")
            app._passo1()
            self.assertEqual(len(app.tree.get_children()), 1)
            app.var_filtro.set("niccolo")
            app._aggiorna_tabella()
            self.assertEqual(len(app.tree.get_children()), 1)
            app.var_filtro.set("nessuno")
            app._aggiorna_tabella()
            self.assertEqual(len(app.tree.get_children()), 0)
            app.var_filtro.set("")
            app._mostra_diff()
            app.update()
            finestre = [w for w in app.winfo_children()
                        if isinstance(w, self.gui.FinestraDiff)]
            self.assertEqual(len(finestre), 1)
            self.assertIn("Niccolò Verdi",
                          finestre[0].testo_originale.get("1.0", "end-1c"))
            self.assertNotIn("Niccolò Verdi",
                             finestre[0].testo_anonimizzato.get("1.0", "end-1c"))
            finestre[0].destroy()
        finally:
            if app._timer_filtro is not None:
                app.after_cancel(app._timer_filtro)
                app._timer_filtro = None
            app.destroy()


    def test_importa_da_excel_gui(self):
        uscita = self.tmp / "uscita-excel"
        lotto.elabora_lotto(self.tmp / "prove", classe=self.tmp / "classe.txt",
                            uscita=uscita, log=lambda *_a: None)
        mappa = lotto.leggi_mappa(uscita / lotto.FILE_MAPPA)
        codice = next(r["codice"] for r in mappa.values() if r["studente"] == "Mario Rossi")
        risposta = self.tmp / "risposta_excel.txt"
        risposta.write_text(
            "codice;errori;omissioni;punti_di_forza;feedback_proposto;incertezza\n"
            f"{codice};nessuno;nessuna;tesi;feedback;bassa\n", encoding="utf-8")
        trascodifica.esegui_trascodifica(risposta, lotto=uscita)
        tabella = uscita / lotto.FILE_VALUTAZIONI
        excel_percorso = uscita / lotto.FILE_VALUTAZIONI_XLSX
        righe = [dict(riga) for riga in comuni.leggi_righe_csv(tabella)]
        for riga in righe:
            if riga["codice"] == codice:
                riga["voto_docente"] = "7,5"
                riga["decisione_docente"] = "Confermo"
        excel.scrivi_xlsx(excel_percorso, trascodifica.CAMPI_TABELLA, righe,
                          trascodifica.LARGHEZZE_COLONNE)
        stato = tabella.stat()
        os.utime(excel_percorso, ns=(stato.st_atime_ns, stato.st_mtime_ns + 60_000_000_000))
        app = self._nuova_app()
        try:
            app.var_uscita.set(str(uscita))
            app.var_classe.set(str(self.tmp / "classe.txt"))
            app._aggiorna_tutto()
            self.assertEqual(app.lbl_esito.cget("text"), self.gui.HINT_EXCEL)
            app._importa_da_excel()
            self.assertIn("Importate 2 modifiche", app.lbl_esito.cget("text"))
            self.assertNotEqual(app.lbl_esito.cget("text"), self.gui.HINT_EXCEL)
            voti = {app.tree.item(i, "values")[0]: app.tree.item(i, "values")[4]
                    for i in app.tree.get_children()}
            self.assertEqual(voti[codice], "7,5")
            riga = next(r for r in comuni.leggi_righe_csv(tabella) if r["codice"] == codice)
            self.assertEqual((riga["voto_docente"], riga["decisione_docente"]),
                             ("7,5", "Confermo"))
            self.assertEqual(len(list((uscita / comuni.CARTELLA_BACKUP)
                                      .glob("NON_CONDIVIDERE_valutazioni*.csv"))), 1)
        finally:
            app.destroy()


    def test_cerca_e_sostituisci_nelle_prove_gui(self):
        uscita = self.tmp / "uscita-cerca"
        app = self._nuova_app()
        try:
            app.var_prove.set(str(self.tmp / "prove"))
            app.var_classe.set(str(self.tmp / "classe.txt"))
            app.var_uscita.set(str(uscita))
            app.var_consegna.set("")
            app.var_griglia.set("")
            app.var_istruzioni.set("")
            app.var_elenco.set("")
            app._passo1()
            mappa = lotto.leggi_mappa(uscita / lotto.FILE_MAPPA)
            codice = mappa["a.txt"]["codice"]
            revisione = uscita / "revisione"
            (revisione / f"{codice}.txt").write_text("Segreto di prova\n", encoding="utf-8")
            app.var_conferma.set(True)
            finestra = self.gui.FinestraCercaRevisione(
                app, uscita, al_dopo=app._dopo_sostituzione_blocco)
            finestra.withdraw()
            finestra.update()
            try:
                finestra.var_trova.set("inesistente")
                self.assertEqual(finestra._cerca(), [])
                self.assertEqual(str(finestra.btn_sostituisci.cget("state")), "disabled")
                finestra.var_trova.set("segreto")
                risultati = finestra._cerca()
                self.assertEqual(len(risultati), 1)
                self.assertEqual(len(finestra.tree.get_children()), 1)
                self.assertEqual(str(finestra.btn_sostituisci.cget("state")), "normal")
                finestra.var_sostituisci.set("[X]")
                finestra._sostituisci()
                self.assertEqual((revisione / f"{codice}.txt").read_text(encoding="utf-8"),
                                 "[X] di prova\n")
                self.assertIn("Sostituite 1 occorrenze", finestra.lbl_esito.cget("text"))
                self.assertFalse(app.var_conferma.get())
                self.assertIn("revisione/", app.lbl_stato.cget("text"))
                copie = list((uscita / comuni.CARTELLA_BACKUP).glob("revisione_*.bak"))
                self.assertEqual(len(copie), 1)

                # Termine cambiato senza premere Cerca: la sostituzione ricalcola da sola
                # (i numeri del riepilogo e il testo sostituito restano coerenti).
                finestra.var_trova.set("prova")
                self.assertEqual(str(finestra.btn_sostituisci.cget("state")), "disabled")
                self.assertIn("premi Cerca", finestra.lbl_esito.cget("text"))
                finestra.var_sostituisci.set("[Y]")
                finestra._sostituisci()
                self.assertEqual((revisione / f"{codice}.txt").read_text(encoding="utf-8"),
                                 "[X] di [Y]\n")
                # "prova" compare anche nell'altra prova revisionata: il ricalcolo lo conta.
                self.assertIn("Sostituite 3 occorrenze in 2 file",
                              finestra.lbl_esito.cget("text"))

                # Testo da cercare uguale a quello di sostituzione: nessuna modifica.
                finestra.var_trova.set("[X]")
                self.assertEqual(len(finestra._cerca()), 1)
                finestra.var_sostituisci.set("[X]")
                finestra._sostituisci()
                self.assertEqual((revisione / f"{codice}.txt").read_text(encoding="utf-8"),
                                 "[X] di [Y]\n")
                self.assertEqual(len(list((uscita / comuni.CARTELLA_BACKUP)
                                          .glob("revisione_*.bak"))), 3)  # 1 + 2 file modificati
            finally:
                finestra.destroy()
        finally:
            app.destroy()

    def test_passo2_richiede_testi_di_revisione(self):
        uscita = self.tmp / "uscita-solo-originale"
        revisione = uscita / "revisione"
        revisione.mkdir(parents=True)
        # C'e' solo la trascrizione originale (usata dal Diff): non e' una prova da inviare.
        (revisione / "testo_originale.txt").write_text("originale\n", encoding="utf-8")
        app = self._nuova_app()
        try:
            app.var_prove.set(str(self.tmp / "prove"))
            app.var_classe.set(str(self.tmp / "classe.txt"))
            app.var_uscita.set(str(uscita))
            app.var_consegna.set(str(self.tmp / "consegna.txt"))
            app.var_griglia.set(str(self.tmp / "griglia.txt"))
            app.var_istruzioni.set("")
            app.var_elenco.set("")
            app.var_conferma.set(True)
            app._passo2()
            self.assertFalse((uscita / lotto.FILE_BUNDLE).exists())
        finally:
            app.destroy()

    def test_controllo_del_lotto(self):
        uscita = self.tmp / "uscita-controllo"
        app = self._nuova_app()
        try:
            app.var_prove.set(str(self.tmp / "prove"))
            app.var_classe.set(str(self.tmp / "classe.txt"))
            app.var_uscita.set(str(uscita))
            app.var_consegna.set(str(self.tmp / "consegna.txt"))
            app.var_griglia.set(str(self.tmp / "griglia.txt"))
            app.var_istruzioni.set("")
            app.var_elenco.set("")
            app._passo1()
            voci = {voce["titolo"]: voce for voce in self.gui.dati_controllo(
                uscita, classe=str(self.tmp / "classe.txt"), proponi_voto=True)}
            self.assertEqual(voci["Testi in revisione"]["livello"], "ok")
            self.assertEqual(voci["Nomi e dati nei testi"]["livello"], "ok")
            self.assertEqual(voci["Abbinamenti"]["livello"], "ok")
            self.assertEqual(voci["File per l'IA"]["livello"], "problema")
            self.assertEqual(voci["Tabella voti"]["livello"], "attenzione")
            # Un nome rimasto in un testo di revisione viene segnalato dal controllo.
            mappa = lotto.leggi_mappa(uscita / lotto.FILE_MAPPA)
            codice = mappa["a.txt"]["codice"]
            revisione = uscita / "revisione"
            (revisione / f"{codice}.txt").write_text("Ciao Mario Rossi\n", encoding="utf-8")
            voci = {voce["titolo"]: voce for voce in self.gui.dati_controllo(
                uscita, classe=str(self.tmp / "classe.txt"), proponi_voto=True)}
            self.assertEqual(voci["Nomi e dati nei testi"]["livello"], "problema")
            self.assertIn(codice, voci["Nomi e dati nei testi"]["dettaglio"])
            self.assertIn("1 elemento in 1 testo", voci["Nomi e dati nei testi"]["dettaglio"])
            (uscita / lotto.FILE_BUNDLE).write_text("Testo con Mario Rossi\n", encoding="utf-8")
            voci = {voce["titolo"]: voce for voce in self.gui.dati_controllo(
                uscita, classe=str(self.tmp / "classe.txt"), proponi_voto=True)}
            self.assertEqual(voci["Dati nel file per l'IA"]["livello"], "problema")
            self.assertIn("Mario Rossi", voci["Dati nel file per l'IA"]["dettaglio"])
            finestra = self.gui.FinestraControllo(
                app, uscita, classe=str(self.tmp / "classe.txt"), proponi_voto=True)
            finestra.withdraw()
            finestra.update()
            try:
                self.assertGreaterEqual(len(finestra.tree.get_children()), 5)
                self.assertIn("da sistemare", finestra.lbl_riepilogo.cget("text"))
            finally:
                finestra.destroy()
        finally:
            app.destroy()

    def test_accessibilita_tastiera_etichette(self):
        app = self._nuova_app()
        try:
            for widget in (app.chip_ocr, app.chip_pdf, app.lbl_stato_pronte,
                           app.lbl_stato_attenzione, app.lbl_stato_escluse,
                           app._lbl_stepper["passo1"]):
                self.assertTrue(widget.bind("<Return>"))
                self.assertTrue(widget.bind("<space>"))
                self.assertEqual(str(widget.cget("takefocus")), "1")
            app._aggiorna_tabella()
            # I widget devono essere visibili perche' l'evento di tastiera venga consegnato:
            # la finestra viene spostata fuori schermo e mostrata un istante.
            app.geometry("+6000+6000")
            app.deiconify()
            app.update()
            app.lbl_stato_pronte.focus_set()
            app.lbl_stato_pronte.event_generate("<Return>")
            app.update()
            self.assertEqual(app._filtro_stato, "pronta")
        finally:
            app.destroy()

    def test_layout_compatto(self):
        app = self._nuova_app()
        try:
            app.update()
            self.assertFalse(app._testata_compatta)
            self.assertEqual(app.lbl_riservatezza.cget("text"), self.gui.TESTO_RISERVATEZZA)
            app._adatta_layout(mock.Mock(widget=app, width=740))
            self.assertTrue(app._testata_compatta)
            self.assertEqual(app.lbl_riservatezza.cget("text"), "Solo locale")
            chip = app.chip_ocr.cget("text")
            self.assertIn("OCR ok" if chip.startswith("\u25cf") else "OCR no", chip)
            self.assertEqual(app.lbl_sottotitolo_testata.winfo_manager(), "")
            # La barra orizzontale compare solo se le colonne non entrano nella finestra.
            app._adatta_scorrimento_elenco(mock.Mock(width=600))
            self.assertEqual(app.scorri_elenco_orizzontale.winfo_manager(), "grid")
            app._adatta_scorrimento_elenco(mock.Mock(width=1400))
            self.assertEqual(app.scorri_elenco_orizzontale.winfo_manager(), "")
            self.assertTrue(app._sottotitoli_card)
            self.assertTrue(all(lbl.winfo_manager() == "" for lbl in app._sottotitoli_card))
            app._adatta_layout(mock.Mock(widget=app, width=1120))
            self.assertFalse(app._testata_compatta)
            self.assertEqual(app.lbl_riservatezza.cget("text"), self.gui.TESTO_RISERVATEZZA)
            self.assertEqual(app.lbl_sottotitolo_testata.winfo_manager(), "pack")
            self.assertEqual(app.scorri_elenco_orizzontale.winfo_manager(), "")
            self.assertTrue(all(lbl.winfo_manager() == "grid" for lbl in app._sottotitoli_card))
        finally:
            app.destroy()


    def test_soglia_layout_da_impostazioni(self):
        impostazioni = self.tmp / self.gui.FILE_IMPOSTAZIONI
        impostazioni.write_text('{"larghezza_compatto": 1200}', encoding="utf-8")
        app = self._nuova_app()
        try:
            self.assertEqual(app._larghezza_compatto, 1200)
            app._adatta_layout(mock.Mock(widget=app, width=1100))
            self.assertTrue(app._testata_compatta)
            app._adatta_layout(mock.Mock(widget=app, width=1300))
            self.assertFalse(app._testata_compatta)
        finally:
            app.destroy()
            impostazioni.unlink(missing_ok=True)
        # Un valore assurdo viene ignorato: resta la soglia predefinita.
        impostazioni.write_text('{"larghezza_compatto": 50}', encoding="utf-8")
        app = self._nuova_app()
        try:
            self.assertEqual(app._larghezza_compatto, self.gui.LARGHEZZA_LAYOUT_COMPATTO)
        finally:
            app.destroy()
            impostazioni.unlink(missing_ok=True)

    def test_annulla_importazione_gui(self):
        uscita = self.tmp / "uscita-annulla"
        lotto.elabora_lotto(self.tmp / "prove", classe=self.tmp / "classe.txt",
                            uscita=uscita, log=lambda *_a: None)
        mappa = lotto.leggi_mappa(uscita / lotto.FILE_MAPPA)
        codice = next(r["codice"] for r in mappa.values() if r["studente"] == "Mario Rossi")
        risposta = self.tmp / "risposta_annulla.txt"
        risposta.write_text(
            "codice;errori;omissioni;punti_di_forza;feedback_proposto;incertezza\n"
            f"{codice};nessuno;nessuna;tesi;feedback;bassa\n", encoding="utf-8")
        trascodifica.esegui_trascodifica(risposta, lotto=uscita)
        tabella = uscita / lotto.FILE_VALUTAZIONI
        excel_percorso = uscita / lotto.FILE_VALUTAZIONI_XLSX
        prima = tabella.read_text(encoding="utf-8")
        righe = [dict(riga) for riga in comuni.leggi_righe_csv(tabella)]
        for riga in righe:
            if riga["codice"] == codice:
                riga["voto_docente"] = "8"
        excel.scrivi_xlsx(excel_percorso, trascodifica.CAMPI_TABELLA, righe,
                          trascodifica.LARGHEZZE_COLONNE)
        excel_prima = excel_percorso.read_bytes()
        app = self._nuova_app()
        try:
            app.var_uscita.set(str(uscita))
            app._importa_da_excel()
            self.assertIsNotNone(app._ultimo_backup_import)
            riga = next(r for r in comuni.leggi_righe_csv(tabella) if r["codice"] == codice)
            self.assertEqual(riga["voto_docente"], "8")
            app._annulla_importazione()
            self.assertIsNone(app._ultimo_backup_import)
            self.assertEqual(tabella.read_text(encoding="utf-8"), prima)
            self.assertEqual(excel_percorso.read_bytes(), excel_prima)
            self.assertIn("Importazione annullata", app.lbl_esito.cget("text"))
            # Secondo clic: non c'e' piu' nulla da annullare (avviso, nessuna eccezione).
            app._annulla_importazione()
        finally:
            app.destroy()


    def test_scansione_privacy_gui(self):
        uscita = self.tmp / "uscita-scan"
        app = self._nuova_app()
        try:
            app.var_prove.set(str(self.tmp / "prove"))
            app.var_classe.set(str(self.tmp / "classe.txt"))
            app.var_uscita.set(str(uscita))
            app.var_consegna.set("")
            app.var_griglia.set("")
            app.var_istruzioni.set("")
            app.var_elenco.set("")
            app._passo1()
            mappa = lotto.leggi_mappa(uscita / lotto.FILE_MAPPA)
            codice = mappa["a.txt"]["codice"]
            revisione = uscita / "revisione"
            (revisione / f"{codice}.txt").write_text(
                "Ciao Mario Rossi\ncontatto mario.rossi@esempio.it\n", encoding="utf-8")
            app._scansiona_revisione()
            app.update()
            finestre = [w for w in app.winfo_children()
                        if isinstance(w, self.gui.FinestraScansionePrivacy)]
            self.assertEqual(len(finestre), 1)
            finestra = finestre[0]
            finestra.withdraw()
            finestra.update()
            try:
                self.assertEqual(len(finestra.tree.get_children()), 2)
                valori = [finestra.tree.item(i, "values")
                          for i in finestra.tree.get_children()]
                self.assertEqual({voce[2] for voce in valori}, {"nome classe", "email"})
                self.assertEqual(str(finestra.btn_apri.cget("state")), "disabled")
                finestra.tree.selection_set(finestra.tree.get_children()[0])
                finestra._aggiorna_pulsanti()
                self.assertEqual(str(finestra.btn_apri.cget("state")), "normal")
                with mock.patch.object(finestra, "al_apri") as apri:
                    finestra._apri_selezionato()
                    apri.assert_called_once_with(codice)
                self.assertIn("2 elementi in 1 testo",
                              finestra.lbl_esito.cget("text"))
                # Il testo si apre nell'editor dalla finestra principale.
                app._apri_codice_revisione(codice)
                app.update()
                editori = [w for w in app.winfo_children()
                           if isinstance(w, self.gui.EditorTesto)]
                self.assertEqual(len(editori), 1)
                editori[0].destroy()
            finally:
                finestra.destroy()
        finally:
            app.destroy()

    def test_zoom_interfaccia(self):
        app = self._nuova_app()
        try:
            self.assertEqual(app._zoom_interfaccia, self.gui.ZOOM_INTERFACCIA_DEFAULT)
            base = float(app.tk.call("tk", "scaling"))
            self.assertEqual(int(app.tree.column("codice", "minwidth")), 80)
            app._cambia_zoom_interfaccia(self.gui.PASSO_ZOOM_INTERFACCIA)
            self.assertEqual(app._zoom_interfaccia, 110)
            self.assertAlmostEqual(float(app.tk.call("tk", "scaling")) / base, 1.1, places=2)
            self.assertEqual(int(app.tree.column("codice", "minwidth")), round(80 * 1.1))
            salvate = json.loads((self.tmp / self.gui.FILE_IMPOSTAZIONI)
                                 .read_text(encoding="utf-8"))
            self.assertEqual(salvate["zoom_interfaccia"], 110)
            app._cambia_zoom_interfaccia(0)
            self.assertEqual(app._zoom_interfaccia, 100)
            self.assertEqual(int(app.tree.column("codice", "minwidth")), 80)
            # Limite massimo: non va oltre e non riscrive nulla di incoerente.
            app._zoom_interfaccia = self.gui.ZOOM_INTERFACCIA_MAX
            app._applica_zoom_interfaccia()
            app._cambia_zoom_interfaccia(self.gui.PASSO_ZOOM_INTERFACCIA)
            self.assertEqual(app._zoom_interfaccia, self.gui.ZOOM_INTERFACCIA_MAX)
        finally:
            app.destroy()
        # Un valore assurdo nel file impostazioni viene ignorato.
        impostazioni = self.tmp / self.gui.FILE_IMPOSTAZIONI
        impostazioni.write_text('{"zoom_interfaccia": 500}', encoding="utf-8")
        app = self._nuova_app()
        try:
            self.assertEqual(app._zoom_interfaccia, self.gui.ZOOM_INTERFACCIA_DEFAULT)
        finally:
            app.destroy()
            impostazioni.unlink(missing_ok=True)


if __name__ == "__main__":
    unittest.main(verbosity=2)
