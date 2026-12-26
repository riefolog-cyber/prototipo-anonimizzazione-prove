# Changelog

Tutte le versioni importanti del prototipo. Formato: [Keep a Changelog](https://keepachangelog.com/it/1.1.0/).

## 0.43.0

- **Nuova funzione: Scansiona privacy dei testi di revisione** (pulsante al punto 1 e menu
  File → "Scansiona i testi in revisione…"). Cerca in tutte le prove attive
  (`revisione/CODICE.txt`, escluse escluse e `testo_originale.txt`) i **nomi di
  `classe.txt`**, i **dati personali** (email, telefoni, codici fiscali) e i **termini
  extra** eventualmente rimasti, con codice, numero di riga, tipo, valore e riga del testo;
  doppio clic (o pulsante) apre il testo nell'editor. La scansione usa una prima passata
  veloce sul testo intero e riga per riga solo per le prove che contengono qualcosa; non
  modifica nulla (`lotto.scansione_privacy`). Il **Controllo del lotto** ha la nuova riga
  "Nomi e dati nei testi" con l'esito e i codici coinvolti.
- **Schede feedback anche in HTML stampabile**: `esporta_feedback` crea, accanto al `.txt`,
  una scheda `.html` per studente (palette e CSS di stampa coerenti, feedback con a capo
  conservati, voto se compilato) e un `indice.html` con i collegamenti alle schede; la
  pulizia delle schede orfane riconosce e rimuove anche i file HTML generati dal programma
  (marcatore dedicato) e lascia intatti quelli aggiunti a mano. Ritorno arricchito con
  `file_html` e `indice`.
- **Zoom dell'interfaccia principale** (menu **Vista**, **Ctrl+più / Ctrl+meno**,
  **Ctrl+Shift+0** per 100%): intervallo 80–140% a passi di 10, salvato in
  `impostazioni_gui.json` (`zoom_interfaccia`). Lo zoom scala i caratteri (tk scaling) e le
  misure in pixel di tabelle e grafici (colonne, altezze righe, barre statistiche); i
  comandi "1/2/3/0" restano sulle sezioni. La barra orizzontale dell'elenco prove compare
  ora quando le colonne non entrano (anche per effetto dello zoom), non solo sotto i 900 px.
- **Griglia strumenti del punto 1** riorganizzata in 3×3 pulsanti (9 strumenti).
- **Test**: 171 test (126 di logica + 45 GUI; 1 saltato se manca LibreOffice).

## 0.42.2

- **Corretto un difetto della ricerca in blocco**: se il termine da cercare veniva cambiato
  senza premere "Cerca", il pulsante di sostituzione restava attivo e il riepilogo di
  conferma mostrava i conteggi del termine precedente. Ora il pulsante si disattiva finché
  non si cerca, con l'avviso "Termine cambiato: premi Cerca per aggiornare i risultati", e
  la sostituzione ricalcola comunque i risultati per il termine attuale prima di chiedere
  conferma. Una sostituzione con testo uguale a quello cercato viene rifiutata con un
  messaggio (prima riscriveva i file creando backup inutili; anche
  `lotto.sostituisci_in_revisione` ora solleva un errore chiaro in quel caso).
- **Corretto un falso positivo del punto 2**: il controllo "Nessun testo" considerava anche
  `revisione/testo_originale.txt` (usato solo dal Diff), quindi si poteva creare un file per
  l'IA senza prove. Ora servono testi di prove attive (`lotto.testi_revisione`).
- **Finestra Controllo del lotto più compatta**: colonne ridotte (Situazione 390, Cosa fare
  280) e larghezza minima 940 px, per stare in schermi da 1024 px.
- **Test**: 168 test (125 di logica + 43 GUI; 1 saltato se manca LibreOffice). Nuove
  verifiche di regressione su termine cambiato, sostituzione con testo uguale e punto 2 con
  il solo `testo_originale.txt`.

## 0.42.1

- **Verifiche riproducibili**: nuovo `pyproject.toml` con la configurazione di `ruff` usata
  per l'analisi statica (regole estese: E, F, W, B, UP, SIM, C4, PIE, RET; ignorate solo
  E501 per le stringhe HTML/prompt e SIM108), nuovo `requirements-dev.txt` (ruff,
  cryptography, Pillow) e `verifiche_sviluppo.bat` che mostra gli strumenti mancanti, propone
  l'installazione, esegue i test e poi `ruff check .`. `avvia_test.bat` ora indica quali
  strumenti opzionali sono presenti e perché eventuali test risultano saltati.
  Con `cryptography` e `Pillow` installati i 3 test della mappa cifrata girano (0 test
  saltati salvo LibreOffice assente).
- **Nuova funzione: Annulla ultima importazione da Excel** (menu File): riporta la tabella
  CSV allo stato precedente l'importazione salvato in `backup/`, senza toccare il file Excel
  compilato dal docente e salvando prima la tabella attuale
  (`trascodifica.annulla_importazione`). La validazione dei backup della tabella è ora
  condivisa (`_risolvi_backup_tabella`).
- **Soglia del layout compatto configurabile**: voce `larghezza_compatto` in
  `impostazioni_gui.json` (predefinita 900, accettata solo tra 800 e 4000).
- **Scorciatoia Ctrl+Shift+I** per "Importa modifiche da Excel".
- **Verifica su file Excel di terze parti**: nuovo test del lettore `.xlsx` con più fogli,
  target non standard, testo condiviso con frammenti multipli, celle senza riferimento,
  numeri e testo calcolato; test opzionale con LibreOffice, se installato. Verifica una
  tantum eseguita anche con un file generato da openpyxl (numeri `7.5`, formule senza valore
  memorizzato, accenti): lettura e import corretti.
- **Avvio più robusto su Windows**: `avvia_gui.bat`, `avvia_test.bat`, `pubblica.bat` e
  `verifiche_sviluppo.bat` verificano che l'interprete funzioni davvero (`python --version`
  / `py -3 --version`) invece di fidarsi di `where`: l'alias di Microsoft Store "python",
  che esiste ma non esegue Python, non blocca più l'avvio.
- **Test**: 167 test (125 di logica + 42 GUI; 1 saltato se manca LibreOffice).
- **Pulizia**: estratto `_risolvi_backup_tabella` (nessuna duplicazione tra ripristino e
  annullamento).

## 0.42.0

- **Nuova funzione: Importa da Excel**: i voti, le decisioni, le note e il `feedback_finale`
  compilati nel file `.xlsx` vengono riportati nella tabella CSV letta dal programma
  (pulsante "Importa da Excel" al punto 3 e voce nel menu File). Nuovo lettore `.xlsx`
  minimale in `excel.py` (solo zip + XML: testi condivisi, celle sparse, limiti di
  dimensione e rifiuto di DTD/entità). Le celle vuote di Excel non cancellano i valori già
  presenti; i numeri scritti da Excel (`6.5`) tornano in formato italiano (`6,5`); i codici
  non presenti in tabella vengono segnalati; prima di scrivere la tabella attuale va in
  `backup/`. Se l'Excel è stato salvato dopo il CSV, la card 3 lo ricorda con un avviso.
- **Nuova funzione: Cerca e sostituisci nelle prove**: dalla griglia di strumenti del punto 1
  una finestra cerca un testo in tutti i file di `revisione/` (prove non escluse), mostra
  codice, occorrenze e prima riga trovata e lo sostituisce in blocco. Prima della
  sostituzione i testi originali vengono copiati in `backup/` (`revisione_*.txt.bak`,
  ultimi 20); `testo_originale.txt` non viene toccato e la conferma di revisione si azzera
  (il file per l'IA va rigenerato).
- **Nuova funzione: Controllo del lotto** (menu File, Ctrl+Shift+K): finestra con i
  controlli da fare prima di condividere il file per l'IA e prima di chiudere il lotto
  (testi mancanti, codici da abbinare, file per l'IA assente o non allineato, nomi/dati
  personali residui, righe incomplete o senza esito, Excel più recente del CSV, mappa in
  chiaro o cifrata) con esito, situazione e "cosa fare".
- **Accessibilità da tastiera**: indicatori OCR/PDF, barra di avanzamento e indicatori
  Pronte/Da controllare/Escluse sono raggiungibili con Tab e attivabili con Invio/Spazio,
  con anello di focus visibile; i Checkbutton mostrano il focus (prima era del colore dello
  sfondo, quindi invisibile).
- **Layout compatto**: sotto i 900 px di larghezza la testata riduce titolo e indicatori
  (senza sovrapposizioni), i sottotitoli delle card vengono nascosti, la barra di stato usa
  la forma breve "Solo locale" e l'elenco prove mostra la barra di scorrimento orizzontale.
  Testi più chiari nell'area risposta e nel pulsante di caricamento.
- **Correzione dei test**: il test `test_cifra_e_decifra_mappa` girava senza `cryptography`
  (falliva) mentre `test_ripristina_mappa_da_backup` veniva saltato senza motivo; il
  decoratore è stato spostato sul test corretto.
- **Test**: 162 test verdi (122 di logica + 40 GUI; 3 saltati senza `cryptography`).

## 0.41.13

- **Corretto un difetto del registro voti**: l'esportazione scrive anche gli `.xlsx` (e ora gli
  `.html`), ma "Svuota lotto" conosceva solo i `.csv`: dopo un export la cartella non sarebbe
  più stata riconosciuta come lotto. Ora `comuni.FILE_REGISTRI` elenca tutti i file prodotti e
  sia l'azzeramento sia il riconoscimento del lotto li includono.
- **Registro voti anche in HTML**: `esporta_registro` salva oltre a CSV e XLSX un rapporto HTML
  stampabile (tabella con righe alternate, nota sulla privacy). Righe condivise da un'unica
  funzione (`_righe_registro`).
- **Backup della mappa gestiti dalla finestra Backup**: l'elenco ora mostra tabella e mappa
  (colonna Tipo, ordinamento per data), con anteprima, confronto affiancato con lo stato
  attuale e ripristino sicuro (`lotto.ripristina_mappa_da_backup`, che valida il percorso e
  salva prima la mappa corrente).
- **Numeri di riga nell'editor**: visibili quando il capo automatico è disattivato (o quando
  si legge un testo con righe lunghe), sincronizzati con lo scorrimento e lo zoom.
- **Scorciatoie da tastiera**: Ctrl+Shift+T statistiche, Ctrl+Shift+B backup, Ctrl+Shift+V
  verifica del file per l'IA (riportate nella guida).
- **Test**: 148 test verdi (113 di logica + 35 GUI); `ruff check` pulito anche con regole
  estese.

## 0.41.12

- **Nuova funzione: esporta statistiche in HTML**: dalla finestra Statistiche il pulsante
  "Esporta HTML" salva `rapporto_statistiche.html`, un rapporto stampabile (CSS coerente con
  il tema, barre percentuali) con prove, file per l'IA, tabella, medie, conferme/modifiche e
  distribuzione dei voti; contiene solo conteggi, nessun nome. Dati raccolti da un'unica
  funzione condivisa (`dati_statistiche`) usata da finestra ed export.
- **Nuova funzione: capo automatico on/off** in editor e anteprime: disattivandolo compare la
  barra orizzontale per leggere righe lunghe (utile per tabelle e testi incollati).
- **Performance**: il filtro della vista tabella è ritardato (debounce 150 ms). Misura: il
  popolamento con 1000 righe costa ~44,5 ms (4,2 ms con 200), quindi non va ripetuto a ogni
  tasto premuto.
- **Pulizia**: rimossi gli alias ridondanti `MAX_FILE_BACKUP`/`MAX_BACKUP_MAPPA` (ora si usa
  `comuni.MAX_BACKUP`); rotazione backup già unificata in `comuni.pota_backup`.
- **Robustezza**: annullati i timer di debounce pendenti alla chiusura delle finestre (niente
  errori Tcl "invalid command name" nell'event loop).
- **Grafica**: righe alternate nelle finestre Tabella e Backup, titolo della testata
  bicolore, separatore sopra la barra comandi dell'editor.
- **Test**: 145 test verdi (112 di logica + 33 GUI); `ruff check` pulito anche con regole
  estese.

## 0.41.11

- **Grafica, quinto passaggio**: titolo della testata bicolore ("Prove" bianco +
  "anonimizzate" ottone), ritmo delle spaziature nelle card rivisto e sottile separatore tra
  area di testo e barra comandi in editor e anteprime.
- **Nuova funzione: vista tabella strutturata**: "Anteprima tabella" ora apre una finestra con
  filtro di ricerca, righe con codice, studente, voto IA, voto docente, decisione e stato di
  compilazione, più il dettaglio completo dello studente selezionato e il pulsante Ricarica.
- **Nuova funzione: confronto backup/tabella attuale**: nella finestra dei backup il pulsante
  "Confronta con l'attuale" apre il Diff affiancato (backup a sinistra, tabella attuale a
  destra) prima di decidere se ripristinare; la finestra Diff accetta etichette e sottotitolo
  personalizzati.
- **Pulizia**: la rotazione dei backup, prima duplicata in `lotto` e `trascodifica`, ora è un
  unico helper condiviso `comuni.pota_backup` (con costante `MAX_BACKUP`); i wrapper esistenti
  restano per compatibilità.
- **Test**: 143 test verdi (112 di logica + 31 GUI); `ruff check .` pulito anche con regole
  estese.

## 0.41.10

- **Grafica, quarto passaggio**: marchio e spaziature della testata delle finestre secondarie
  rivisti, fumetti di aiuto sui chip OCR/PDF, cursore a mano su tutti i pulsanti (GUI e
  finestre), bordo della card attiva sincronizzato con lo stepper.
- **Nuova funzione: colonna "Voto docente" nell'elenco prove**: ogni riga mostra il voto
  preso dalla tabella (colonna ordinabile, letta con cache sul file: nessun rallentamento
  finché la tabella non cambia).
- **Nuova funzione: Verifica file per l'IA** (menu File): esegue su richiesta i controlli di
  fuga (nomi della classe) e di dati personali residui (email, telefoni, codici fiscali) e
  mostra il rapporto in una finestra, con dimensione del file.
- **Correzione**: il timer della ricerca dell'editor (debounce) non resta più pendente
  quando la finestra viene chiusa, evitando un errore Tcl nell'event loop.
- **Test**: 142 test verdi (112 di logica + 30 GUI); `ruff check .` pulito anche con regole
  estese.

## 0.41.9

- **Grafica, terzo passaggio**: marchio più grande e spaziature riviste nella testata di
  editor, anteprime e Diff; interlinea più leggibile nel testo; fumetti di aiuto sui chip
  OCR/PDF; nello stepper la sezione raggiunta resta evidenziata e anche la card
  corrispondente mostra il bordo in colore.
- **Nuova funzione: finestra Backup della tabella** (menu File → Ripristina tabella da
  backup…): elenco dei backup con data, dimensione, anteprima della tabella e ripristino con
  doppio clic o pulsante. Sostituisce il selettore di file (non si può scegliere per errore un
  file estraneo) e salva prima la tabella attuale.
- **Accessibilità**: con Invio nell'elenco delle prove si apre la prova selezionata (oltre al
  doppio clic).
- **Pulizia**: la finestra Statistiche usa il formattatore di voti condiviso
  (`trascodifica._formatta_voto`) invece di duplicarlo; l'elenco dei backup è indicizzato sui
  soli file leggibili.
- **Test**: 140 test verdi (112 di logica + 28 GUI); `ruff check .` pulito anche con regole
  estese.

## 0.41.8

- **Grafica, secondo passaggio**: chip OCR/PDF ridisegnati come pillole scure con punto colorato
  (verde/ambra) invece di sfondi saturi; nello stepper la sezione raggiunta resta evidenziata
  (pillola petrolio) e l'hover ha un fondo dedicato; toolbar dell'editor riorganizzata su due
  righe.
- **Editor più ricco**: **trova e sostituisci** ("Sostituisci"/"Sostituisci tutti",
  annullabili in un solo passo grazie al comando `replace` del widget Text), **riga corrente
  evidenziata**, **Ctrl+H** per saltare al campo di sostituzione.
- **Prestazioni**: la ricerca nell'editor è ritardata (debounce 150 ms): digitando nel campo
  di ricerca il testo non viene ri-scansionato a ogni tasto; "Sostituisci tutti" usa una sola
  espressione regolare e una sola modifica del testo invece di N cicli cerca/cancella/inserisci.
- **Pulizia e verifica**: nessun codice morto (scansione di funzioni e costanti); `ruff check`
  pulito anche con regole estese; nessun nuovo rilievo di sicurezza nella review.
- **Test**: 140 test verdi (112 di logica + 28 GUI).

## 0.41.7

- **Grafica rinnovata**: nuovo tema **"petrolio e ottone"** (fondo carta calda, superfici
  bianche, testata petrolio profondo con marchio ottone, gradiente ottone → terracotta →
  petrolio). Aggiornati intestazione, stepper (con hover dedicato), card, pulsanti e padding,
  campi, elenco prove, scrollbar (con stato attivo), menu, barra di stato, editor, anteprime,
  finestra Diff e rapporto HTML esportato.
- **Nuova funzione: Statistiche del lotto** (menu File): finestra con riepilogo numerico
  (prove, file per l'IA, tabella, medie dei voti e delle proposte IA, conferme/modifiche) e
  grafici a barre disegnati su Canvas (solo libreria standard) per stato delle prove,
  studenti da abbinare e distribuzione dei voti del docente, con pulsante **Aggiorna**.
- **Nuova funzione: zoom del testo** in editor e anteprime (Ctrl+più/Ctrl+meno, Ctrl+rotella,
  Ctrl+0 per ripristinare).
- **Pulizia**: eliminati tutti i rilievi delle regole ruff estese (argomenti inutilizzati
  nei lambda di test); la scansione di funzioni, metodi e costanti non ha trovato codice
  morto.
- **Test**: 140 test verdi (112 di logica + 28 GUI); `ruff check .` pulito anche con regole
  estese. Nuovi test per lo zoom dell'editor e la finestra delle statistiche.

## 0.41.6

- **Compatibilità PDF senza Poppler**: nuovo lettore PDF interno (solo libreria standard:
  `zlib` + parser dei flussi di contenuto) usato quando `pdftotext` non è installato.
  Gestisce flussi `FlateDecode`, stringhe letterali con escape e ottali, stringhe
  esadecimali (anche UTF-16 con BOM), operatori `Tj`/`TJ`/`'`/`"` e a capo da `Td`/`TD`/`T*`,
  ignorando immagini, font, indici e oggetti compressi. Poppler resta preferito quando c'è
  ed è comunque necessario per l'OCR dei PDF scansionati (`pdftoppm`).
- **Indicatori**: il chip PDF ora riflette la disponibilità di `pdftoppm` (OCR dei PDF
  scansionati), perché la lettura dei PDF con testo è sempre disponibile; la guida spiega
  la differenza.
- **Test**: 138 test verdi (112 di logica + 26 GUI); `ruff check .` pulito. Nuovi test per
  flussi compressi e non, esclusione delle immagini, escape/stringhe esadecimali, PDF non
  valido, fallback senza Poppler e lettura del PDF di esempio.

## 0.41.5

- **Sicurezza**: "Cifra mappa" ora rimuove la mappa in chiaro dopo aver creato il file cifrato
  (prima restava su disco e la protezione era solo apparente), con messaggio chiaro se la
  rimozione non riesce. Il controllo prima di aprire o copiare il file per l'IA legge il file
  una sola volta e segnala anche email, telefoni e codici fiscali residui
  (`anonimizza.dati_personali_residui`), oltre ai nomi della classe.
- **Nuova funzione: registro voti**: dal menu File (o con `trascodifica.esporta_registro`)
  esporti in CSV e XLSX un registro compatto delle sole righe compilate dal docente
  (studente, codice, voto IA, voto docente, decisione, note), ordinato per studente; il
  registro anonimo contiene solo i codici. I file `NON_CONDIVIDERE_registro_voti*` restano in
  locale e vengono rimossi da "Svuota lotto".
- **Controlli di coerenza**: il riepilogo della tabella (F5 e anteprima) segnala anche le
  righe con decisione ma senza voto e quelle con voto ma senza decisione; il calcolo
  ripristina ogni cella una sola volta (meno lavoro per riga).
- **Pulizia**: costante `MAX_BACKUP_MAPP` rinominata `MAX_BACKUP_MAPPA`; il testo estratto
  dai PDF viene letto con l'helper condiviso `leggi_bytes_limitato`.
- **Test**: 133 test verdi (107 di logica + 26 GUI); `ruff check .` pulito. Nuovi test per
  dati personali residui, registro voti (CSV/XLSX e versione anonima), esportazione del
  registro dalla GUI, conferma con dati residui, cifratura che rimuove il chiaro e
  azzeramento che rimuove i registri.

## 0.41.4

- **Nuova funzione: ripristino tabella da backup**: nel menu **File** c'è "Ripristina
  tabella da backup…"; il programma elenca i backup della tabella in `backup/`, controlla
  che il file scelto sia davvero un backup del lotto (cartella corretta, prefisso previsto,
  nessun collegamento simbolico, limiti di dimensione), salva la tabella corrente prima di
  sovrascriverla e ripristina CSV e `.xlsx` abbinato (se il backup non ha l'Excel, rimuove
  quello attuale per evitare disallineamenti).
- **Statistiche nella tabella**: `riepilogo_tabella` calcola in un'unica passata conteggi di
  compilazione, media/minimo/massimo e distribuzione dei voti del docente, media delle
  proposte IA, quante proposte coincidono o sono state modificate, voti non numerici ed
  eventuali valori IA non validi. L'anteprima tabella e la barra di stato (F5) mostrano il
  riepilogo esteso; `_voto_numerico` e `_formatta_voto` condividono la normalizzazione dei
  voti (virgola, punto, `/10`).
- **Robustezza e pulizia**: la lettura dei CSV in `comuni.leggi_righe_csv` usa l'helper
  condiviso `leggi_bytes_limitato` (rimossa la lettura duplicata); i nomi delle schede
  feedback normalizzano gli spazi multipli nel nome dello studente; il ripristino backup
  evita file fuori dalla cartella `backup/`.
- **Test**: 129 test verdi (105 di logica + 24 GUI); `ruff check .` pulito. Nuovi test per
  statistiche del riepilogo, ripristino tabella da backup (con e senza `.xlsx`, rifiuto di
  file estranei), riepilogo dettagliato nella GUI (decisioni/note/feedback/voti non validi)
  e ripristino dal menu della GUI.

## 0.41.3

- **Prestazioni**: la lingua OCR viene interrogata solo quando serve (immagini o PDF
  scansionati, non per TXT/DOCX/ODT o PDF con testo incorporato); i pulsanti secondari
  della GUI vengono individuati una sola volta e filtrati se distrutti; gli indicatori
  OCR/PDF non vengono riconfigurati se lo stato non cambia; rimossa una `stat()` ridondante
  nella creazione del file per l'IA; lettura del file cifrato tramite l'helper condiviso
  `leggi_bytes_limitato`.
- **Robustezza e coerenza**: il nome del file cifrato della mappa (`FILE_MAPPA_CIFRATA`) è
  condiviso in `comuni.py`; "Svuota lotto." riconosce e rimuove anche la mappa cifrata
  (anche quando resta solo il file `.enc`); il rapporto HTML esportato usa la palette "carta
  e bordeaux" (fondo avorio, testata prugna, accento oro); rimosso il parametro inutilizzato
  `progresso_queue` da `_fine_lavoro`.
- **Test**: 124 test verdi (102 di logica + 22 GUI); `ruff check .` pulito. Nuovi test per
  lingua OCR non interrogata su TXT/PDF con testo, azzeramento con mappa cifrata, limite del
  file cifrato, palette del rapporto HTML, cache dei pulsanti secondari e degli indicatori
  OCR/PDF.

## 0.41.2

- **Grafica**: nuovo tema **"carta e bordeaux"** (fondo avorio, superfici bianche, testata
  prugna scura, accento oro, gradiente oro → rosa → prugna); aggiornati tutti i colori
  residui di testata, chip, stepper, barra di stato, editor, anteprime, finestra Diff e
  risposta; i testi di modifica usano superfici bianche e colori diff dedicati.
- **Sicurezza**: il pulsante di apertura apre solo cartelle e file di tipo noto (`.md`,
  `.txt`, `.csv`, `.xlsx`, `.html`, `.pdf`), bloccando eseguibili ed estensioni sconosciute.
- **Prestazioni**: il gradiente viene ridisegnato solo al cambio di dimensione/colori;
  l'hover sullo stepper usa una cache (nessun accesso al disco); filtro e ordinamento
  precalcolano una sola volta le chiavi senza accenti/maiuscole; la finestra Diff inserisce
  il testo a blocchi; la coda di avanzamento è limitata; l'Excel ripulisce ogni cella una
  sola volta per XML e altezza riga; il bundle converte in UTF-8 una sola volta; la
  scansione DTD XML lavora sui byte (meno memoria rispetto alla decodifica latin-1); la
  lettura CSV alza il limite di cella a quello del file; il timer dei tooltip non viene
  sovrascritto e quello di autosave/filtro viene annullato in modo sicuro.
- **Robustezza**: azzeramento del lotto che continua anche se un file non è rimovibile;
  backup di mappa e tabella con nomi univoci anche nello stesso istante (microsecondi +
  contatore); `leggi_righe_csv` segnala gli errori CSV con un messaggio chiaro; i `.bat`
  usano `py -3` se `python` manca, aggiornano il PATH in modo sicuro e `pubblica.bat`
  controlla commit, tag e push.
- **Manutenzione e test**: rimossi parametri/assegnazioni inutilizzati, `contextlib.suppress`
  e commenti mirati; 118 test verdi (98 di logica + 20 GUI), ruff pulito anche con regole
  estese.

## 0.41.1

- **Sicurezza**: scansione DTD/entita' XML anche per contenuti UTF-16 senza BOM (prima il
  controllo sui byte poteva essere aggirato); protezione CSV estesa a ogni spazio Unicode
  prima di `=`, `+`, `-`, `@`.
- **Prestazioni e robustezza**: percorsi Tesseract/Poppler aggiunti al PATH confrontando i
  componenti (nessun falso positivo da sottostringhe); senza Pillow l'OCR usa l'originale
  senza copiarlo; l'editor non si blocca se autosave o file non sono verificabili e chiede
  conferma prima di sovrascrivere uno stato non leggibile.
- **Manutenzione**: `contextlib.suppress`, `zip(..., strict=True)`, `dict.fromkeys` e
  comprehension al posto di cicli e `try`/`except`; rimossa la funzione inutilizzata
  `leggi_testo`; URL del repository aggiornato; `pubblica.bat` legge versione e tag da
  `comuni.VERSIONE`; ruff pulito (anche con regole estese BLE/PERF); 113 test verdi
  (94 di logica + 19 GUI).

## 0.41.0

- **Grafica**: restyling completo della GUI con palette indaco/viola e accento ambra, testata blu
  notte con marchio esagonale "PA", striscia gradiente, stepper ridisegnato, card con badge
  Canvas e ombra, pulsanti strumento in griglia; editor, anteprima e Diff condividono la nuova
  testata.
- **Interfaccia**: finestra **Diff** collegata al flusso (originale e anonimizzato affiancati,
  blocchi modificati evidenziati, lettura protetta con limite di 20 MB e messaggi d'errore);
  barra di avanzamento e pulsante Annulla ospitati nella barra di stato, pulsanti secondari
  disattivati durante i lavori, gestione robusta se la finestra viene chiusa mentre si lavora.
- **Sicurezza**: cifratura della mappa con PBKDF2-SHA256 a 600.000 iterazioni (decifratura
  compatibile con i file legacy a 100.000), rifiuto delle password vuote, backup della mappa in
  chiaro preesistente prima della decifratura, messaggio chiaro se `cryptography` manca;
  `azzera_lotto` rimuove anche `rapporto_revisione.html` e non segue i collegamenti simbolici;
  il filtro del backup mappa non tocca i backup delle tabelle; `testo_originale.txt` accoda le
  nuove estrazioni senza sovrascrivere file illeggibili o oltre il limite; il bundle verifica
  la dimensione reale UTF-8; rimozione di caratteri invisibili/bidirezionali da CSV, Excel e
  risposta; surrogati e `\ufffe`/`\uffff` rimossi dall'XML; righe CSV malformate normalizzate;
  creazione profilo ripulita in caso di errore; rimozione delle schede feedback di studenti non
  più in tabella; numero fisso italiano riconosciuto oltre ai cellulari.
- **Robustezza**: estensione controllata anche per il singolo file, output OCR oltre 20 MB
  rifiutato, TSV Tesseract raggruppato per pagina con confidenza validata, `CREATE_NO_WINDOW`
  per i comandi esterni su Windows, tab/interruzioni di riga nel DOCX, dialoghi con giustificazione
  e percorsi protetti da input non validi, gestione `TclError` alla fine dei lavori.
- **Manutenzione**: normalizzati i fine riga di `lotto.py`, rimossi import e funzioni inutilizzati,
  `ruff check` pulito; 110 test verdi (91 di logica + 19 GUI).

## 0.40.2

- **Sicurezza**: lettura limitata del file `.enc` della mappa (difesa da file enormi) e della mappa in chiaro durante la cifratura.
- **Manutenzione**: rotazione dei backup della mappa in `backup/` (ultimi 20) per evitare crescita illimitata della cartella.
- **Codice**: commento del parallelismo OCR allineato al valore effettivo (4); ruff pulito; 93 test verdi.

## 0.40.1

- **Sicurezza/integrità**: scrittura atomica del file `.enc` della mappa; il file cifrato viene rimosso dopo la decifratura.
- **Thread safety**: annullamento dell'operazione gestito con `threading.Event`.
- **Performance**: OCR parallelo portato da 2 a 4 lavoratori.

## 0.40.0

- **Sicurezza**: cifratura opzionale della mappa identità con password (Fernet/PBKDF2) e decifratura.
- **Qualità**: validazione della risposta dell'IA: avviso per voti fuori scala (0-10) oltre a codici sconosciuti e duplicati.
- **Interfaccia**: finestra "Diff" che confronta testo originale e testo anonimizzato.
- **Codice**: salvataggio del testo originale estratto durante l'anonimizzazione; ruff pulito; 93 test verdi.

## 0.39.0

- **Prestazioni**: barra di avanzamento reale durante l'anonimizzazione (prove elaborate su totale) e pulsante "Annulla".
- **Interfaccia**: pulsante "Esporta HTML" per il rapporto di revisione (apribile nel browser e stampabile in PDF); pulsante "Sostituzioni" che mostra le corrispondenze segnaposto = originale.
- **Codice**: `elabora_lotto` accetta callback di progresso e annullamento; ruff pulito; 93 test verdi.

## 0.38.0

- **Sicurezza**: backup automatico della mappa identità in `backup/` con timestamp prima di
  ogni nuova anonimizzazione o correzione studente.
- **Interfaccia**: tooltip di aiuto sui pulsanti principali; auto-save dell'editor ogni 2
  minuti con recupero all'apertura; notifica sonora a fine operazione.
- **Prestazioni**: cache della mappa già basata su data e dimensione (nessuna modifica).
- **Pulizia**: `ruff check` senza errori; 93 test verdi.

## 0.37.0

- **Dati**: la tabella finale segnala i codici ripetuti nella risposta dell'IA (vale solo
  l'ultima riga), sia nella GUI sia da riga di comando; prima la riga precedente spariva
  senza avviso.
- **Robustezza**: esclusione/reinclusione di una prova e correzione dello studente mostrano
  un messaggio chiaro se il file non si puo' rinominare o la mappa non si puo' scrivere;
  l'anteprima della tabella gestisce anche un CSV malformato.
- **Interfaccia**: testo del pulsante uniformato a "Reincludi nel lotto".
- **Pulizia**: `ruff check` senza errori; 93 test verdi.

## 0.36.0

- **Grafica**: nuovo tema moderno (slate + blu + verde smeraldo), palette più contrastata,
  stepper e barra di stato aggiornati, pulsanti e card più puliti.
- **Usabilità**: scorciatoie Ctrl+1/2/3/0 per saltare ai passi, menu tasto destro sulla riga
  dell'elenco prove (apri, copia codice, escludi/reinclude, correggi studente), messaggio
  quando l'elenco è vuoto.
- **Prestazioni**: conteggio parole/caratteri dell'editor aggiornato anche dopo l'ultima
  battuta, con timer annullato alla chiusura.
- **Codice**: ruff pulito, nessun file utente toccato.

## 0.35.0

- **Sicurezza del flusso**: la conferma "Ho letto e corretto i testi" si azzera quando
  rilanci il punto 1, quando cambi cartella prove o cartella di uscita e quando ripristini
  la demo. Il punto 3 controlla anche che la cartella di uscita non sia dentro le prove.
  Un percorso salvato non valido non blocca più l'avvio.
- **Prestazioni**: lo stato della prova selezionata viene letto dalla cache creata durante
  l'aggiornamento dell'elenco, senza due controlli sul disco a ogni clic; F5 ricontrolla
  anche OCR e PDF appena installati, senza riavviare il programma.
- **Dati**: i nomi duplicati in `classe.txt` e in mappa vengono confrontati anche senza
  accenti (`Mario Rossi` = `Mario Ròssi`); il timer del filtro viene annullato alla chiusura.
- **Robustezza**: una cartella profili non leggibile non blocca più l'avvio; la creazione
  di un profilo non sovrascrive una cartella comparsa nel frattempo; eccezioni degli
  strumenti esterni più precise; timestamp dei backup con fuso orario locale.
- **Pulizia**: import ordinati e nomi regex aggiornati; `ruff check` non segnala errori.
- **Test**: +1 di logica (`test_carica_classe_deduplica_accenti`); il flusso GUI controlla
  che la conferma si azzeri dopo un nuovo punto 1. Totale: 75 test di logica + 18 GUI (93).

## 0.34.0

- **Restyling dell'interfaccia**: palette azzurro/teal più luminosa, testata blu notte con
  marchio arrotondato e pillola versione; card con filo di accento in alto, testata tinta,
  badge numerati arrotondati e ombra; pulsanti secondari bianchi con bordo; barra di stato
  blu notte; editor e anteprima coordinati.
- **Barra di avanzamento cliccabile** sotto la testata: Percorsi, 1 Anonimizza, 2 File per
  l'IA e 3 Tabella. Mostra con ✓ i file già presenti e porta alla sezione scelta.
- **Menu del tasto destro sui percorsi**: copia il percorso oppure apre la cartella del file.
- **Sicurezza**: il file per l'IA ha un limite complessivo di 40 MB e i testi in revisione
  vengono letti con il limite di 20 MB; i profili nuovi usano la lettura limitata a 5 MB;
  le impostazioni vengono lette con il limite di 5 MB; la copia del file per l'IA e la
  lettura della risposta usano letture limitate; la cartella di uscita non può stare dentro
  la cartella delle prove; i caratteri bidirezionali sono rimossi dalle celle e da Excel;
  le cartelle non leggibili producono un messaggio chiaro invece di un errore tecnico.
- **Prestazioni**: la ricerca nell'editor si ferma alle prime 3000 corrispondenze per non
  bloccare testi enormi; il conteggio di parole e caratteri si aggiorna al massimo ogni
  mezzo secondo; le letture ripetute della risposta dell'IA usano un unico metodo limitato.
- **Codice**: rimossa la vecchia funzione di controllo dimensione non più usata; meno
  duplicazioni nella lettura della risposta e nei messaggi di errore.
- **Test**: +1 di logica (`test_bundle_rifiuta_revisione_troppo_grande`) e +1 GUI
  (`test_cartella_dentro_e_cartella_uscita`); i test del flusso controllano anche la barra
  di avanzamento. Totale: 74 test di logica + 18 GUI (92).

## 0.33.0

- **Restyling dell'interfaccia**: nuova palette blu/teal più contrastata, fascia di
  intestazione delle card più marcata con badge più grande e accento bianco, ombra leggera
  sotto le card, tabella con righe più alte e intestazioni più nette, editor e anteprima con
  etichetta "Modifica"/"Sola lettura" nella testata.
- **Editor e anteprima**: annulla/ripeti con Ctrl+Z e Ctrl+Y; nel file per l'IA, nella tabella
  e nella diagnostica il pulsante **Ricarica** rilegge il contenuto dal disco; il pulsante
  **Re includi nel lotto** usa lo stile secondario (non più rosso).
- **Sicurezza e robustezza**: nuove letture di testo con limite in byte anche per editor,
  anteprima, richiesta voto, classe, elenchi e file di consegna/griglia/istruzioni; l'editor
  non sovrascrive un file se la lettura iniziale non è riuscita; controllo DTD/entità su tutto
  l'XML di DOCX/ODT (non solo sui primi 64 KB); nomi file delle schede feedback ricavati da un
  codice sanificato (nessun percorso); virgolette nel nome del foglio Excel escapate come
  attributo XML; tipi delle impostazioni salvate verificati (una stringa "false" non attiva
  più la proposta di voto); errori di apertura file gestiti; eccezioni ristrette.
- **Prestazioni e robustezza**: `lotto.stati_prove` legge la cartella `revisione/` una sola
  volta per tutto l'elenco (una `scandir` invece di due controlli per riga); il controllo dei
  duplicati nei nomi confronta senza maiuscole/minuscole e rimuove gli avvisi vecchi quando il
  duplicato non c'è più; i file di testo ANSI vengono letti correttamente anche in estrazione.
- **Test**: +7 di logica (`test_lettura_testo_limitato`, `test_nome_foglio_con_virgolette`,
  `test_stati_prove_in_blocco`, `test_duplicati_senza_maiuscole_e_avviso_ricalcolato`,
  `test_scheda_feedback_codice_insicuro`, `test_xml_con_dtd_dopo_commento_rifiutato`,
  `test_txt_in_ansi`) e +3 GUI (`test_editor_annulla_e_ripeti`,
  `test_editor_file_troppo_grande_non_sovrascritto`, `test_anteprima_ricarica`).
  Totale: 73 test di logica + 17 GUI (90).

## 0.32.0

- **Restyling della grafica**: card con fascia di intestazione tinta e barra di accento,
  palette più contrastata; barra degli strumenti e piè di pagina di editor e anteprima su
  fondo tenue coerente.
- **Filtro cliccabile per stato**: gli indicatori Pronte, Da controllare ed Escluse filtrano
  l'elenco con un clic (secondo clic: filtro tolto); il conteggio mostra "N di M prove" e il
  filtro si azzera con un nuovo lotto.
- **Editor e anteprima**: in basso compare la posizione del cursore ("Riga X, colonna Y").
- **Anteprima tabella in-app**: pulsante "Anteprima tabella" nella sezione 3, con riepilogo
  righe/voti, dettagli per studente, apostrofo di protezione ripristinato e nota oltre 200 righe.
- **Salva risposta**: salva il testo incollato in `risposta_agente.txt` senza creare la tabella;
  risposta oltre 2 MB rifiutata al salvataggio e segnalata come troncata al caricamento.
- **Limiti e robustezza**: PDF oltre 100 pagine rifiutati con messaggio chiaro (Poppler limita
  il rendering a 101 pagine); nomi duplicati (anche per maiuscole/minuscole e spazi) rimossi da
  `carica_classe`; testi di aiuto aggiornati.
- **Test**: +3 di logica (`test_carica_classe_deduplica`, `test_anteprima_tabella`,
  `test_limite_pagine_pdf`); i test GUI controllano filtro stati, posizione cursore,
  anteprima tabella e salva risposta. Totale: 66 test di logica + 14 GUI (80).

## 0.31.0

- **Restyling completo della grafica**: palette blu notte/teal più chiara, testata con badge
  versione e sottotitolo, card con badge circolari numerati, sottotitolo e barra di accento;
  campi con bordo di focus, pulsanti e intestazioni dell'elenco più leggibili; barra di stato
  più compatta. Editor e anteprima hanno testata, barra di ricerca, area testo e piè di pagina
  coerenti.
- **Riepilogo visivo degli stati** nell'elenco prove: tre indicatori colorati (Pronte, Da
  controllare, Escluse) aggiornati con filtro e ordinamento; le righe `DA_ABBINARE` restano
  in ambra.
- **Indicatori OCR/PDF cliccabili**: mostrano una guida con lo stato degli strumenti, cosa
  funziona senza e i comandi di installazione (anche menu Guida → Strumenti OCR e PDF).
  **F1** apre "Come si usa".
- **Editor più sicuro**: se il file viene modificato da un altro programma dopo l'apertura,
  il salvataggio chiede conferma (risposta predefinita: no) prima di sovrascrivere;
  annullando, il testo esterno resta intatto.
- **Sicurezza**: lettura dei file di testo (classe, elenchi, consegna, griglia, istruzioni)
  tollerante anche ai file ANSI/cp1252; CSV limitati a 20 MB; testo dei PDF limitato a 20 MB;
  XML interni di DOCX/ODT rifiutati se contengono DTD o entità; immagine non leggibile o
  troppo grande segnalata con un messaggio chiaro; nome profilo limitato a 60 caratteri e
  cartelle profilo non valide ignorate; nomi schede feedback limitati a 80 caratteri e resi
  univoci; caratteri di controllo rimossi dal nome del foglio Excel; lettura
  dell'intestazione del file per l'IA limitata a 256 KB; scrittura atomica con `fsync`.
- **Prestazioni e robustezza**: pagine PDF ordinate numericamente (1, 2, ..., 10) invece che
  alfabeticamente; un solo controllo dello stato di ogni prova nell'elenco; elenco aggiornato
  con cancellazione in blocco; controllo dei duplicati in una sola passata; lettura di classe
  ed elenchi con un unico helper; errori di lettura del file per l'IA gestiti nella copia
  negli appunti; apostrofo di protezione rimosso anche per celle che iniziano con tabulazione.
- **Pulizia**: rimosse le chiavi colore non usate; stato delle prove centralizzato in
  `stato_prova`; testi di aiuto aggiornati.
- **Test**: +6 di logica (`test_lettura_testo_in_ansi`, `test_limite_dimensione_csv`,
  `test_elenco_profili_ignora_cartelle_non_valide`, `test_stato_prova`,
  `test_xml_con_dtd_rifiutato`, `test_ordine_pagine_naturale`) e +2 GUI
  (`test_editor_avviso_modifica_esterna`, `test_guida_strumenti`).
  Totale: 63 test di logica + 14 GUI (77).

## 0.30.0

- **`pubblica.bat`**: doppio clic → esegue i test, poi `git add`, `commit`, tag `v0.30.0`,
  `push` e `push --tags`; se un test non passa la pubblicazione si ferma.
- **Test aggiunti per la GUI** (funzioni finora scoperte):
  - `test_bundle_contiene_voto`: `_bundle_contiene_voto` restituisce `None` se il file manca,
    `True` se l'intestazione chiede la proposta di voto, `False` altrimenti;
  - `test_riepilogo_tabella`: il riepilogo di F5 riporta righe e voti del docente compilati
    ("Tabella: 2 righe, 1 con voto del docente compilato.").
- Totale test: 57 di logica + 12 GUI (69).

## 0.29.0

- **Test per le correzioni della 0.28.0**: `test_fine_lavoro_senza_console` (GUI: con
  `sys.stdout`/`sys.stderr` assenti, come in `pythonw`, la gestione dell'errore non solleva
  eccezioni e lo stato torna disponibile) e `test_nome_foglio_excel` (apostrofi ai bordi
  rimossi, caratteri vietati sostituiti, nome vuoto → "Foglio").
- **Documentazione**: corretta una frase residua nel README ("il registro dice" → "la barra
  di stato dice") dopo la rimozione del registro operazioni.
- Totale test: 57 di logica + 10 GUI (67).

## 0.28.0

- **Correzione GUI**: se il programma viene avviato senza console (es. `pythonw`),
  `sys.stderr` è `None` e la traccia d'errore scritta in console faceva fallire la gestione
  dell'errore stesso. Ora la traccia si stampa solo se esiste una console; il messaggio in
  finestra resta sempre.
- **Excel**: il nome del foglio viene ripulito anche da apostrofi/spazi ai bordi (Excel non li
  accetta) oltre ai caratteri vietati e al limite di 31 caratteri.
- Revisione completa dello stato 0.26/0.27 (`gui_lotto.py`, `excel.py`, `estrai_testo.py`,
  `anonimizza.py`, `lotto.py`, `trascodifica.py`, `comuni.py`, test): nessun altro difetto
  bloccante trovato.
- Totale test invariato: 56 di logica + 9 GUI (65).

## 0.27.0

- Revisione del restyling 0.26.0 (GUI, `anonimizza.py`, `lotto.py`, `trascodifica.py`,
  `estrai_testo.py`, `comuni.py`, test): nessun difetto bloccante trovato.
- **Test aggiunti** per comportamenti della 0.26.0 rimasti scoperti:
  - `test_testo_sicuro_csv` esteso alle celle con spazi iniziali prima di `= + - @`
    (e verifica che un testo normale non venga toccato);
  - `test_ripristina_cella_con_spazi` (ripristino dell'apostrofo con spazi, cella vuota);
  - `test_schema_termini_riusato` (espressione regolare di `compila_termini` riusata su più
    prove; elenco vuoto → `None`).
- Totale test: 56 di logica + 9 GUI (65).

## 0.26.0

- **Restyling completo della grafica** (tkinter): nuova palette e tipografia coerenti,
  testata con marchio, indicatori OCR/PDF con pallino di stato e barra di accento;
  card con barra colorata laterale, badge numerati e spaziature riviste; pulsanti con
  stati hover/pressed/disabilitato più chiari; elenco prove con righe più alte e colori
  di stato (verde "pronta", grigio "esclusa", ambra "da controllare"); barra di stato
  ridisegnata con indicatore "Solo locale"; finestre di modifica e anteprima con testata,
  barra di ricerca, conteggio parole/caratteri e piè di pagina coerente.
- **Correzione importante**: la finestra `EditorTesto` (doppio clic su una prova, "Modifica…")
  chiamava metodi definiti per errore in `AnteprimaTesto` e non si apriva. Ora editor e
  anteprima condividono una base comune (`_FinestraTesto`) con ricerca (Ctrl+F, Invio
  successiva, Maiusc+Invio precedente, Esc pulisci), conteggio parole e salvataggio (Ctrl+S).
- **Nuova funzione**: ricerca nel testo con evidenziazione di tutte le occorrenze e
  conteggio ("3 di 12") in editor e anteprima; pulsante "Modifica…" anche per
  `classe.txt` e per i termini extra.
- **Robustezza GUI**: dopo il passo 1 l'etichetta del file per l'IA si aggiorna subito
  (prima restava quella della cartella precedente); chiusura con conferma se un'operazione
  è ancora in corso; controllo del file per l'IA unificato; traccia degli errori in console
  per la diagnostica; lettura della risposta e del file precedente limitata a 2 MB senza
  caricare file enormi in memoria.
- **Sicurezza**: protezione da formule Excel estesa anche a celle con spazi iniziali prima
  di `= + - @` (e ripristino coerente nelle schede feedback); lettura limitata degli XML
  interni di DOCX/ODT anche se l'intestazione zip dichiara una dimensione falsa; limite di
  80 megapixel per le immagini prima dell'OCR; file di configurazione (classe, elenchi,
  consegna, griglia, istruzioni) rifiutati oltre 5 MB; nome del foglio Excel ripulito da
  caratteri vietati e limitato a 31 caratteri; `stdin` chiuso per i comandi esterni.
- **Prestazioni**: espressione regolare dei termini compilata una sola volta per lotto
  (riusata su tutte le prove); tabella CSV e XLSX calcolate da un'unica passata; letture
  limitate con `read(n)` invece di caricare il file intero; singola scansione della cartella
  prove nel riepilogo; niente liste inutili per verificare la presenza di testi in revisione.
- **Pulizia**: rimossi i metodi duplicati/fuori posto tra editor e anteprima, le funzioni
  `scrivi_tabella`/`scrivi_tabella_xlsx` (sostituite da `_scrivi_tabelle`) e i controlli
  `hasattr` non più necessari; gestione errori più chiara da riga di comando (`anonimizza.py`,
  `lotto.py`).
- **Revisione del restyling**: rimossi colore e stile non usati (`primario_chiaro`,
  `TitoloCard.TLabel`, `Sfondo.TFrame`), tolto l'aggiornamento doppio del conteggio parole,
  semplificata la centratura delle finestre e la gestione dei tag dell'elenco: le righe
  `DA_ABBINARE` restano sempre in ambra e non vengono più sovrascritte dal colore di stato;
  un errore di lettura nell'editor viene mostrato nella barra in basso.
- **Correzioni dopo il controllo a schermo**: nell'editor e nell'anteprima la barra
  inferiore (conteggio parole/caratteri e pulsanti Salva/Chiudi o Copia testo/Chiudi)
  era tagliata fuori dalla finestra. Ora la barra viene disposta prima dell'area testo e
  resta visibile anche ridimensionando la finestra.
- **Editor unico per file**: con doppio clic, clic ravvicinati sulla stessa riga o
  riapertura dello stesso file non si creano più due finestre di revisione. La finestra
  già aperta viene riportata in primo piano e conserva le modifiche non salvate; il
  registro viene ripulito alla chiusura dell'editor.
- **Test**: +1 test di logica (`test_limite_dimensione_file_configurazione`) e +2 test GUI
  (`test_editor_modifica_e_cerca`, `test_editor_unico_per_file`). Totale: 54 test di logica
  + 9 GUI (63).

## 0.25.0

- **CSV leggibili anche se salvati in ANSI**: se un file (mappa, tabella, elenco) viene
  modificato a mano e salvato in ANSI (Blocco note di Windows), la lettura ripiega su cp1252
  invece di bloccarsi con un errore di decodifica. In scrittura resta UTF-8 con BOM.
- **Robustezza GUI**: il riepilogo voti (F5) non può più far fallire l'aggiornamento se la
  tabella è illeggibile (qualsiasi errore di lettura viene ignorato).
- **Restyling**: nella barra di stato la nota sulla riservatezza ("Nessun dato esce dal
  computer tranne…") è in grassetto, così resta distinguibile dal messaggio di stato.
- **Test**: +2 di logica (`test_lettura_csv_in_ansi`, `test_prompt_con_consegna_mancante`).
  Totale: 53 test di logica + 7 GUI (60).

## 0.24.0

- **Revisione completa** dei moduli dopo le ultime modifiche; nessun difetto bloccante
  trovato, nessun codice morto residuo (elenchi di import e costanti verificati).
- **Test mancante aggiunto**: `test_controllo_nomi_nel_bundle` (test GUI) verifica che il
  file per l'IA non contenga nomi della classe e che, se un nome viene aggiunto, il controllo
  di fuga lo segnali e chieda conferma (risposta negativa blocca l'operazione).
- **Restyling**: barra di stato con testo più leggibile (10 pt) e suggerimento sotto
  l'elenco ("Doppio clic … Ctrl+F … Esc …") spostato su una riga propria, così non viene
  troncato nelle finestre strette.

## 0.23.0

- **Controllo di fuga prima dell'invio**: "Apri file per l'IA" e "Copia per la chat" cercano
  nel file i nomi dell'elenco studenti (`classe.txt`); se ne trovano uno o più, avvisano con
  l'elenco e chiedono conferma (risposta predefinita: **no**) ricordando di controllare
  `revisione/` e rigenerare il file al punto 2.
- **Guida → Guida rapida (file)**: apre `GUIDA_RAPIDA.md` dall'applicazione.
- **Indicazioni in finestra**: sotto i percorsi compare "I percorsi scelti e il profilo
  vengono ricordati per il prossimo avvio."; accanto all'elenco è indicato anche
  "Ctrl+F cerca nell'elenco; Esc svuota il filtro".
- **Robustezza e prestazioni**: contro dei segnaposto per categoria (niente più conteggio
  lineare per ogni nuovo termine); il vecchio flusso a file singolo legge i testi con
  `utf-8-sig` (BOM tollerato) e segnala con messaggio chiaro consegna/griglia illeggibili;
  i `.txt` oltre **20 MB** vengono rifiutati con messaggio esplicito.
- Test: nessuna modifica alle suite esistenti (51 logica + 6 GUI).

## 0.22.0

- **Rimosso il pannello "Registro operazioni"** (e il pulsante "Copia registro"): la finestra
  è più corta e leggibile. L'esito di ogni operazione compare nella **barra di stato** in
  basso (es. "Cartella prove: 2 file trovati (2 .txt)...", "File per l'IA pronto: 2 prove
  incluse...", "Salvato: ...", "Lotto azzerato: rimossi N file."). Gli avvisi importanti sono
  ora finestrelle esplicite: impostazioni non più valide all'avvio, prove senza testo dopo il
  punto 1, proposta di voto mancante, codici sconosciuti nella risposta dell'IA.
- Pulizia del codice collegato: rimossi `txt_log`, `_log`, `_copia_registro`, la card del
  registro, i colori/font usati solo lì e il parametro `espandi` di `_crea_card`.
- Test GUI aggiornati per leggere la barra di stato / gli avvisi invece del registro.

## 0.21.0

- **GUI più comoda**: **Ctrl+F** porta il cursore nel campo di ricerca dell'elenco ed **Esc**
  lo svuota; **F5** ("Aggiorna elenco") riporta nel registro quante righe della tabella hanno
  già il voto del docente compilato; nuovo menu **File → Apri cartella backup**.
- **Elenco più leggibile**: intestazioni con spaziatura, righe leggermente più alte.
- **Prestazioni**: la mappa locale non viene più riletta a ogni tasto del filtro (cache per
  data/dimensione del file, invalidata automaticamente quando la mappa cambia).
- **Robustezza**: la scrittura CSV ignora chiavi in eccesso (file modificati a mano),
  la rotazione dei backup salta i file non leggibili, `_leggi_xml` con **limite di 20 MB**
  sugli XML interni di `.docx`/`.odt` (difesa da archivi anomali), rotella del mouse
  utilizzabile anche con rotelle ad alta precisione.
- **Pulizia**: rimossa logica ridondante in `_dimensiona_finestra` e la duplicazione tra
  "Modifica testo" e il doppio clic sull'elenco.
- Test: nessuna modifica alle suite esistenti (51 test di logica + 6 GUI).

## 0.20.0

- **Impostazioni salvate non più "avvelenate" da percorsi spariti**: all'avvio i percorsi
  salvati che non esistono più (cartelle spostate/rimosse) vengono scartati con un avviso nel
  registro e si torna al valore predefinito (prima la GUI restava bloccata su una cartella
  inesistente e il passo 1 non caricava nulla). Anche il profilo salvato viene verificato.
- **Controllo percorsi prima di partire**: i passi 1 e 2 avvisano con l'elenco esatto dei file
  indicati che non esistono ("Elenco studenti: …", "Consegna: …") invece di fallire a metà.
- Errori leggibili se `classe.txt` o l'elenco termini non sono leggibili (`RuntimeError` con
  il percorso del file), sia nel flusso a lotti sia in quello a file singolo.
- Pulizia: rimossa una definizione duplicata di `_posiziona` in `AnteprimaTesto`.
- Test: +1 di logica (classe/elenco mancanti) e +2 GUI (impostazioni vecchie scartate,
  percorsi inesistenti che bloccano i passi). Totale 51 logica + 6 GUI (57).

## 0.19.0

- **Supporto `.docx` e `.odt`**: i documenti Word/OpenDocument entrano nel lotto come i `.txt`
  (estrazione solo con zip + XML, nessuna libreria esterna; file rotti segnalati nel rapporto
  come errore di estrazione).
- **Riepilogo immediato della cartella prove**: appena scegli (o digiti) la cartella, il
  registro dice quanti file supportati ci sono e di quali tipi; se non ne trova, elenca le
  estensioni presenti e ricorda che le sottocartelle non vengono lette. Riepilogo anche
  all'avvio; messaggi d'errore con l'elenco completo dei formati.
- Test: +4 di logica (docx, odt, docx non valido, docx nel lotto) e +1 GUI (riepilogo
  cartella). Totale 50 logica + 4 GUI (54).

## 0.18.0

- Excel: il filtro automatico viene scritto solo se c'è almeno una riga dato (un file con il
  solo header resta valido per Excel/LibreOffice).
- Test di robustezza: escape XML nel foglio (`& < >`), tutti gli XML interni del `.xlsx`
  verificati come ben formati, tabella vuota senza filtro, test diretto di `senza_accenti`.
  Totale: 46 test di logica + 3 GUI (49).

## 0.17.0

- **Tolleranza agli accenti persi dall'OCR**:
  - l'anonimizzazione sostituisce anche le varianti senza accenti dei termini dell'elenco e dei
    nomi della classe ("Niccolo" viene tolto come "Niccolò") — protezione più solida;
  - l'abbinamento studente cerca i nomi su testo normalizzato: "Niccolo Verdi" viene abbinato
    a "Niccolò Verdi".
- GUI: se consegna o griglia non sono indicate (o il file non esiste), prima di creare il file
  per l'IA compare una conferma ("il feedback dell'IA sarà generico: continuare?").

## 0.16.0

- **Correzione abbinamento studente dalla GUI**: pulsante **"Studente..."** in sezione 1 —
  con un dialogo si corregge il nome abbinato al codice selezionato (caso tipico:
  `DA_ABBINARE` per OCR incerto). Aggiorna solo la mappa locale, in modo atomico
  (`lotto.imposta_studente`).
- Le righe `DA_ABBINARE` sono evidenziate nel colore di attenzione e il conteggio mostra
  "N da abbinare".

## 0.15.0

- **Guida → Diagnostica**: finestra di sola lettura con versione del programma, Python/tkinter,
  sistema, Tesseract/Poppler con versione, percorsi correnti, stato della cartella di uscita
  e link al repository; pulsante "Copia testo" per incollarla in una segnalazione.
- AnteprimaTesto generalizzata (file o testo) con pulsante **Copia testo** e stato
  "Copiato negli appunti"; usata anche per la diagnostica.
- `estrai_testo.versioni_strumenti()` per leggere in sicurezza le versioni di Tesseract e Poppler.
- Nuova **`GUIDA_RAPIDA.md`** di una pagina per il docente (6 passi + promemoria).
- Test: +1 di logica (versioni strumenti), +1 GUI (diagnostica).

## 0.14.0

- **Test GUI versionati** (`test_gui.py`): flusso completo in finestra nascosta (anonimizza →
  bundle → tabella CSV/XLSX → schede feedback → svuota lotto) e profilo/preferenze; i test
  vengono saltati automaticamente se manca un desktop.
- **`avvia_test.bat`**: doppio clic esegue tutte le suite e mostra l'esito.
- Backup: copia con `copyfile` (data del backup = adesso), così la rotazione ordina
  correttamente per età reale dei salvataggi.

## 0.13.0

- GUI: pulsante **Anteprima** in sezione 2 — apre il file per l'IA in una finestra di sola
  lettura (centrata, Esc per chiudere) per controllarlo senza aprire editor esterni.
- `backup/` con **rotazione**: restano i 20 file più recenti; i più vecchi vengono rimossi
  automaticamente a ogni ricalcolo.
- Registro operazioni con limite di righe (taglio delle più vecchie) per sessioni lunghe.

## 0.12.0

- **Feedback personalizzato conservato**: se il docente aveva modificato `feedback_finale`
  (diverso da `feedback_proposto`), ricalcolando la tabella quel testo resta al suo posto;
  esito e registro indicano quanti feedback personalizzati sono stati conservati.
- GUI: titolo della finestra con la versione; lettura della risposta IA nel riquadro con
  limite a 2 MB (come da file); piccola pulizia: selezione riga gestita da un solo helper.
- Da terminale: `lotto.py --versione` e `trascodifica.py --versione`.

## 0.11.0

- **Protezione dei voti del docente**: rifacendo "3) Crea la tabella finale" la tabella
  precedente (CSV e XLSX) viene salvata in `backup/` con data e ora, e i valori già inseriti
  (`voto_docente`, `decisione_docente`, `note_docente`) vengono conservati per codice.
  Esito e registro indicano quanti valori sono stati conservati e dov'è il backup.
- Profilo di valutazione selezionato ricordato nelle preferenze; menu File → "Apri cartella
  profili".
- Sicurezza: `percorsi_profilo` rifiuta nomi non validi; l'azzeramento del lotto rimuove
  anche la cartella `backup/`.
- Pulizia: controllo automatico degli import (nessun import inutilizzato nei moduli).

## 0.10.0

- **Profili di valutazione**: in cima a Percorsi menu a tendina + "Carica" + "Nuovo...".
  Un profilo è una cartella in `profili/` con `consegna.txt`, `griglia.txt`, `istruzioni.txt`:
  "Carica" collega i tre percorsi in un clic, "Modifica..." aggiorna direttamente il profilo.
- Profilo d'esempio **"Tema argomentativo"** con fasce di voto nella griglia.
- "Nuovo..." precompila dai testi attuali o dai fac-simile di `modelli/` se i campi sono vuoti.
- Nomi dei profili sanificati (path traversal e nomi riservati di Windows); l'elenco dei nomi
  riservati è stato spostato in `comuni.py` e riusato da trascodifica e profili.

## 0.9.0

- Valutazione adattabile: nuovo campo facoltativo **"Istruzioni per l'IA"** (GUI) /
  `--istruzioni` (terminale), inserito nel file per l'IA come "ISTRUZIONI AGGIUNTIVE DEL
  DOCENTE"; se in contrasto con le regole universali prevalgono queste ultime.
- Nuova cartella `modelli/` con fac-simile di consegna, griglia (con fasce di voto
  facoltative) e istruzioni aggiuntive, pronti da copiare e adattare.
- README: sezione "Adattare la valutazione" che distingue regole universali e parti
  personalizzabili.

## 0.8.0

- Nuovo file Excel leggibile `NON_CONDIVIDERE_valutazioni_da_confermare.xlsx` (generato senza
  librerie esterne): intestazione in grassetto, prima riga bloccata, filtro, **colonne
  larghe e testo a capo automatico** con altezza riga calcolata. Il CSV gemello resta.
- "Apri tabella (Excel)" apre il file `.xlsx`.
- Se l'IA omette la proposta di voto, oltre all'avviso viene preparato `richiesta_voto.txt`
  (istruzioni + contenuto del file per l'IA), copiabile negli appunti con un clic.
- Azzeramento lotto aggiornato (rimuove anche `.xlsx` e `richiesta_voto.txt`).

## 0.7.2

- Eliminato il divieto "NON assegnare un voto" anche dal vecchio prompt (`anonimizza.py` e
  esempio): ora la proposta di voto non vincolante è ammessa in tutti i flussi.
- GUI: "Apri file per l'IA" e "Copia per la chat" bloccano un file non coerente con la
  casella "proposta di voto" e chiedono di premere "2) Crea il file per l'agente IA";
  l'etichetta di stato diventa arancione con "da rigenerare (premi 2)" se il file è vecchio.
- Demo: file per l'IA rigenerato con la richiesta di proposta di voto.
- Test: confermata l'assenza di "NON assegnare voti" quando la proposta è attiva.

## 0.7.1

- Richiesta della proposta di voto resa esplicita nel file per l'IA: "la tabella DEVE avere
  8 colonne, voto_proposto e motivazione_voto non vanno mai omesse" più una riga di esempio.
- Avviso automatico se il file per l'IA chiedeva la proposta di voto e la risposta dell'IA
  non contiene `voto_proposto`/`motivazione_voto` (in GUI e da terminale).
- GUI: riga di stato del file per l'IA ("pronto: include / SENZA proposta di voto") e
  promemoria di rigenerarlo quando si cambia la casella "Chiedi all'IA anche una proposta
  di voto".

## 0.7.0

- Editor dei testi: avviso se si chiude con modifiche non salvate, titolo con `*` e stato
  "Modifiche non salvate", finestra centrata sopra quella principale.
- Rotella del mouse: non scorre più la finestra principale quando il puntatore è sopra una
  finestra di modifica.
- Lettura dei file `.txt` con BOM UTF-8 tollerato.
- Igiene del repository: `.gitattributes` per i fine riga, questo changelog, tag di versione.

## 0.6.0

- Estrazione (OCR/PDF) di più prove in parallelo (fino a 2 lavoratori), ordine dei file
  preservato nel rapporto.
- Menu File: "Aggiorna elenco (F5)", "Apri cartella feedback"; scorciatoia F5.
- Rimossa una costante inutilizzata in `trascodifica.py`.

## 0.5.0

- "Svuota lotto" rimuove anche `NON_CONDIVIDERE_schede_feedback/`.
- Difesa da prompt injection: il testo delle prove è trattato solo come contenuto.
- Schede feedback: ripristinato l'apostrofo di protezione CSV (`'=`, `'+`, …).
- Errori di Tesseract/Poppler tradotti in messaggi leggibili.
- Barra dei menu File/Guida con "Informazioni" (versione e link al repository).

## 0.4.0

- Ordinamento dell'elenco al clic sulle intestazioni (freccia ▲▼).
- Lavoro in background su coda thread-safe; ricarica dell'ultima risposta all'avvio.
- Nomi file riservati di Windows gestiti; regex dei nomi compilate una volta per lotto.
- Versione del progetto mostrata nell'intestazione.

## 0.3.0

- Interfaccia grafica a pulsanti con avvio da `avvia_gui.bat`: revisione con editor
  integrato, esclusione reversibile, filtro con debounce, svuota lotto, preferenze salvate,
  barra di stato e registro operazioni.

## 0.2.0

- Flusso a lotti per la classe: codici casuali, mappa identità locale, file unico per
  l'agente IA, trascodifica della risposta nella tabella del docente, esclusione, test.

## 0.1.0

- Prototipo iniziale: anonimizzazione locale di testo/PDF/immagini con OCR, rapporto di
  revisione, prompt per l'agente senza voto automatico.
