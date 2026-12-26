# Guida rapida per il docente

1. **Avvia**: doppio clic su `avvia_gui.bat`. La barra in alto (Percorsi · 1 · 2 · 3)
   mostra con ✓ le sezioni pronte e porta a quella scelta con un clic (sotto la testata
   petrolio profondo con il marchio ottone PA e la striscia gradiente). Con il tasto destro
   su un percorso lo copi o apri la sua cartella.
2. **Prepara** (una volta): metti le prove in una cartella (`.txt`, `.docx`, `.odt`, `.pdf`,
   immagini; le sottocartelle non vengono lette) e crea `classe.txt` (un nome e cognome per
   riga; puoi aprirlo con **Modifica…** accanto al percorso). Per criteri già pronti scegli un
   **Profilo di valutazione** in alto e premi **Carica** (es. "Tema argomentativo").
3. **1) Anonimizza le prove** → controlla i testi in `revisione/` (doppio clic sulla riga:
   **Ctrl+F** cerca, **Ctrl+S** salva, **Ctrl+Z** annulla, **Ctrl+Y** ripete; con
   **Ctrl+rotella** ingrandisci il testo; cerca e sostituisci dalla barra in alto; in basso vedi parole,
   caratteri, posizione del cursore
   e i pulsanti Salva/Chiudi, sempre visibili) e correggi ciò che serve. Clic sugli indicatori
   **Pronte / Da controllare / Escluse** per filtrare l'elenco (secondo clic: togli il filtro).
   Se riapri lo stesso file, torna
   la finestra già aperta. Se il file è stato cambiato da un altro programma, l'editor chiede
   conferma prima di sovrascriverlo. Per escludere una prova premi **Escludi dal lotto**.
   Se compare `DA_ABBINARE`, seleziona la riga e premi **Studente…** per abbinarla a mano.
   Dagli strumenti in cima alla sezione: **Apri revisione/rapporto**, **Esporta HTML**,
   **Sostituzioni**, **Diff** (confronto affiancato originale/anonimizzato), **Cifra/Decifra
   mappa** (opzionale, serve `cryptography`) e **Cerca nelle prove** (trova e sostituisce un
   testo in tutti i file di `revisione/`, con copia in `backup/`).
4. **2) Crea il file per l'agente IA** (spunta la conferma; la casella "proposta di voto" è
   facoltativa). Se rilanci il punto 1 o cambi cartella prove/uscita, la conferma si azzera:
   rileggi i testi prima di premere 2). → usa **Anteprima** (barra in basso con Copia testo/Ricarica/Chiudi sempre visibile)
   / **Copia per la chat** e incollalo in una chat IA.
   Se mancano consegna o griglia il programma chiede conferma (feedback generico).
   Per un controllo in più: menu **File → Verifica file per l'IA…** (nomi e dati personali
   residui nel rapporto).
5. **3) Crea la tabella finale**: incolla la risposta dell'IA (puoi conservarla con **Salva
   risposta**), premi il pulsante e apri l'`.xlsx` oppure guarda **Anteprima tabella** senza
   aprire Excel (filtro, righe e dettaglio per studente, con pulsante **Ricarica** per rileggere il file). Compila solo `voto_docente`, `decisione_docente`, `note_docente`: **il voto è
   tuo**. Se compili l'`.xlsx`, premi **Importa da Excel** (o **Ctrl+Shift+I**) per riportare voti, decisioni e note
   nella tabella letta dal programma (con copia in `backup/`); **File → Annulla ultima
   importazione da Excel** torna indietro senza toccare il file Excel. Se ricalcoli la tabella, i tuoi valori vengono conservati (e salvati in `backup/`);
   dal menu **File → Ripristina da backup…** puoi recuperare una copia precedente
   (con anteprima) e
   con **File → Esporta registro voti…** salvare un registro compatto (con nomi o anonimo).
   Il menu **File → Statistiche del lotto…** mostra grafici di stati, voti e proposte IA;
   **File → Controllo del lotto…** (**Ctrl+Shift+K**) elenca cosa controllare prima di
   condividere il file per l'IA (testi mancanti, nomi residui, righe incomplete);
   nell'editor **Ctrl+rotella** (o Ctrl+più/Ctrl+meno) ingrandisce il testo;
   il menu **Vista** (o **Ctrl+più/Ctrl+meno**, **Ctrl+Shift+0** per 100%) regola lo zoom
   dell'interfaccia; **File → Scansiona i testi in revisione…** cerca nomi e dati residui.
6. **Crea schede feedback** per avere un `.txt` e un `.html` stampabile per studente, con
   `indice.html` (le schede di studenti non più presenti in tabella vengono rimosse);
   **Svuota lotto…** per ricominciare (rimuove anche l'eventuale mappa cifrata).

Promemoria:

- Solo `DA_CONDIVIDERE_con_agente.md` va all'IA; tutto il resto resta in locale.
- Clic sugli indicatori **OCR/PDF** in alto per sapere cosa serve; **F1** apre la guida.
  Dopo aver installato OCR o PDF, premi **F5** per ricontrollare.
- Se qualcosa non funziona: menu **Guida → Diagnostica** (copia il testo per assistenza).
- Test automatici: `avvia_test.bat`.
- Guida completa: `README.md` — novità per versione: `CHANGELOG.md`.
- Da usare solo con prove sintetiche finché l'istituto non autorizza la procedura.
