# Coord Bagnoli – Gestionale atti, governance e archivio documentale

Questo repository contiene una versione statica, pronta per GitHub Pages, del gestionale di consultazione costruito a partire dal file **Strumento_analisi_decreti_CdR_Bagnoli_2022_2026.xlsx**.

L’applicazione è stata pensata per un impiego istituzionale leggero, senza database e senza server, così da poter essere pubblicata rapidamente su GitHub e incorporata nel sito **Coord Bagnoli** realizzato con Google Sites. Il perimetro attuale comprende i decreti del Commissario, le Cabine di regia, le relazioni automatiche tra atti, l’archivio file e il presidio delle anomalie documentali.

## Struttura del progetto

Il progetto è composto da:

- `index.html` per l’interfaccia web;
- `styles.css` per l’impianto grafico;
- `app.js` per logiche di filtro, ricerca, esportazione e lettura di un nuovo Excel;
- `data.js` come dataset pubblicato di default;
- `build_data.py` per rigenerare `data.js` a partire da un file Excel aggiornato.

## Funzioni disponibili

L’applicazione consente di consultare un cruscotto sintetico, navigare una timeline integrata degli atti, filtrare i decreti per anno, categoria e funzione, analizzare le Cabine di regia, ispezionare le relazioni tra atti, esplorare l’archivio documentale ed evidenziare le anomalie da presidiare. Ogni riga è apribile in dettaglio tramite pannello laterale. È inoltre disponibile l’esportazione CSV delle viste filtrate.

È presente anche il pulsante **“Importa Excel aggiornato”**, che permette di caricare dal browser un nuovo workbook con la medesima struttura, senza modificare il codice e senza dover ricostruire il sito. Questa funzione è particolarmente utile per aggiornamenti periodici interni.

## Pubblicazione su GitHub Pages

Creare un nuovo repository GitHub, ad esempio `coord-bagnoli-gestionale`, e caricare tutti i file contenuti in questa cartella nella root del repository.

Successivamente, in GitHub, aprire **Settings → Pages**, scegliere **Deploy from a branch**, selezionare il branch principale e la cartella **root**, quindi salvare. Dopo la pubblicazione, GitHub fornirà un URL pubblico del tipo `https://<utente>.github.io/coord-bagnoli-gestionale/`.

## Incorporamento in Google Sites

Nel sito Google **Coord Bagnoli**, aprire la pagina desiderata, scegliere **Inserisci → Incorpora → URL**, incollare l’URL GitHub Pages del gestionale e confermare. Per una resa migliore è consigliabile usare un incorporamento a tutta larghezza. L’interfaccia è stata progettata in modo compatto, con intestazione contenuta, così da risultare leggibile anche in embed.

## Aggiornamento del dataset pubblicato

Quando si vuole aggiornare stabilmente il dataset pubblicato, è possibile sostituire il file Excel di origine e rigenerare `data.js` con il comando:

```bash
python build_data.py Strumento_analisi_decreti_CdR_Bagnoli_2022_2026.xlsx data.js
```

Una volta rigenerato il file, basta effettuare un nuovo commit su GitHub. In alternativa, per verifiche rapide o uso interno, è sufficiente utilizzare il caricamento locale dall’interfaccia.

## Apertura diretta dei PDF o dei file di archivio

L’applicazione mostra i percorsi archivistici presenti nell’Excel. Se si desidera che i link ai documenti si aprano direttamente dal gestionale, occorre caricare nel repository anche le cartelle documentali mantenendo coerente la struttura dei percorsi. In assenza dei file, il gestionale resta comunque pienamente utilizzabile come strumento di consultazione istruttoria.

## Evoluzioni consigliate

Questa prima versione è adatta alla consultazione, al presidio istruttorio e alla pubblicazione rapida. In una seconda fase potrà essere estesa con autenticazione, workflow di validazione, collegamento a Google Sheets o Airtable, fascicoli delle Conferenze di servizi, tagging evoluto, report automatici e schede atto stampabili.

