# Monitoraggio eventi esterni – I-Com

Lo script raccoglie gli eventi pubblici collegati ai temi e ai progetti di I-Com, aggiorna un file Excel e ogni venerdì prepara il materiale per la mail settimanale per area e progetto.

Funziona in due modalità, da scegliere in `config.yaml` (voce `motore`):
- **gratuito** (impostato di default): ricerca Google tramite **Apify** ed estrazione dei dati con regole automatiche. Non usa intelligenza artificiale a pagamento. La selezione finale della mail si fa con il **ChatGPT dell'ufficio**, incollando un file già pronto.
- **claude**: usa l'intelligenza artificiale di Claude via API. È più precisa ma a pagamento (circa 40-60 $ al mese).

## Cosa fa e quando (modalità gratuita)

| Passaggio | Frequenza |
|---|---|
| 1. **Fonti fisse** (Infoparlamento, 24 ORE Eventi, TEHA InnoTech Hub): legge gli elenchi degli eventi e tiene quelli pertinenti ai temi I-Com | ogni giorno |
| 2. **Ricerca Google con Apify**: per ogni tema fa 3 ricerche, apre le pagine dei risultati e ne estrae i dati. **Disattivata dal 20/11/2026** perché portava molte pagine non pertinenti; si lancia solo a mano con `--ricerca-web` | solo a mano |
| 3. **Modulo target** (facoltativo): cerca i nomi dei soggetti target nelle pagine e nei programmi degli eventi | ogni giorno, se attivo |
| 4. **Excel** aggiornato | ogni giorno |
| 5. **Materiale per la mail**: bozza automatica + file da incollare in ChatGPT | venerdì |

Ogni evento riceve un punteggio di **pertinenza**, calcolato dalle parole chiave del tema trovate nel titolo e nel testo, con un bonus per Roma e uno più piccolo per Milano. Gli eventi in altre città entrano solo con un punteggio alto e nella mail stanno in fondo, al massimo uno per area.

I dati sono estratti con regole fisse, non da un'intelligenza artificiale, quindi possono contenere errori: per esempio una data di scadenza scambiata per la data dell'evento. Per questo nell'Excel ogni evento ha la colonna "Dati da verificare", e il file per ChatGPT gli chiede di controllare i link.

## File

| File | A cosa serve |
|---|---|
| `monitor.py` | lo script |
| `config.yaml` | motore, temi, progetti, fonti fisse, struttura della mail, soggetti target: **è l'unico file da modificare** |
| `eventi_icom.xlsx` | l'Excel (colonne Luogo, Pertinenza e Dati da verificare per filtrare) |
| `mail/mail_eventi_AAAA-MM-GG.txt` | bozza automatica della mail, costruita con le regole |
| `mail/per_chatgpt_AAAA-MM-GG.txt` | istruzioni ed elenco degli eventi da incollare in ChatGPT, per la mail definitiva |
| `monitor.db` | archivio storico (non cancellarlo) |
| `monitor.log` | registro delle esecuzioni |

## Installazione su Mac (una volta sola)

Se hai già fatto i passaggi con Python e le librerie, salta ai punti 2 e 3.

1. **Cartella e librerie**, nel Terminale:
   ```
   mkdir -p ~/monitor_eventi && unzip -o ~/Desktop/monitor_eventi_icom.zip -d ~/monitor_eventi && cd ~/monitor_eventi
   python3 -m pip install -r requirements.txt
   ```
2. **Account Apify (gratuito)**: registrati su https://apify.com con l'email di lavoro. Poi vai in **Settings → API & Integrations** e copia il **Personal API token**.
3. **Salva il token**, sostituendo il testo tra virgolette:
   ```
   echo 'export APIFY_TOKEN="il-tuo-token"' >> ~/.zshenv
   ```
   Poi chiudi e riapri il Terminale.

## Primo avvio

```
cd ~/monitor_eventi
python3 monitor.py --tema "Underwater - cavi sottomarini"   # prova su un tema
python3 monitor.py --ricerca-web                       # esecuzione completa
python3 monitor.py --solo-excel --mail                 # prova del materiale per la mail
```
La prima esecuzione completa può richiedere 10-20 minuti, perché apre molte pagine.

## Il venerdì: come preparare la mail

1. Alle 7:30 lo script crea i due file nella cartella `mail` e apre la bozza in TextEdit.
2. Apri `per_chatgpt_….txt`, seleziona tutto (Cmd+A), copia (Cmd+C) e incollalo in una nuova chat del **ChatGPT dell'ufficio**.
3. ChatGPT controlla i link, scarta gli eventi sbagliati e scrive la mail nel formato abituale.
4. Rileggi, correggi e invia.

La bozza automatica (`mail_eventi_….txt`) serve come riferimento o come ripiego se ChatGPT non è disponibile.

## Esecuzione automatica ogni mattina

Incolla tutto il blocco nel Terminale:
```
cat > ~/Library/LaunchAgents/it.icom.monitoreventi.plist <<EOF
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>Label</key><string>it.icom.monitoreventi</string>
  <key>ProgramArguments</key>
  <array>
    <string>/bin/zsh</string>
    <string>-c</string>
    <string>cd ~/monitor_eventi && $(which python3) monitor.py</string>
  </array>
  <key>StartCalendarInterval</key>
  <dict><key>Hour</key><integer>7</integer><key>Minute</key><integer>30</integer></dict>
</dict>
</plist>
EOF
launchctl load ~/Library/LaunchAgents/it.icom.monitoreventi.plist
```
- Lanciarlo subito: `launchctl start it.icom.monitoreventi`
- Sospenderlo: `launchctl unload ~/Library/LaunchAgents/it.icom.monitoreventi.plist`

## Comandi utili

```
python3 monitor.py --mail                prepara subito il materiale per la mail
python3 monitor.py --solo-excel --mail   lo rifà dall'archivio, senza nuove ricerche
python3 monitor.py --ricerca-web         forza la ricerca Google anche se oggi non è previsto
python3 monitor.py --tema "nome tema"    ricerca su un solo tema
python3 monitor.py --target              attiva il modulo target per questa esecuzione
python3 monitor.py --solo-excel          rigenera l'Excel senza nuove ricerche
```

## Costi (modalità gratuita)

- Il piano gratuito di Apify comprende 5 dollari di utilizzo al mese. La ricerca Google costa circa 1,80 dollari ogni 1.000 pagine di risultati.
- Con 21 temi, 3 ricerche per tema e due esecuzioni a settimana si usano circa 550-600 pagine di risultati al mese, cioè circa 1 dollaro: **resta dentro il piano gratuito**.
- Le fonti fisse, l'apertura delle pagine e l'estrazione dei dati non usano Apify e sono gratuiti.
- Se il credito gratuito finisce, Apify blocca le ricerche fino al mese successivo, senza addebiti. Il consumo si vede nella console di Apify, alla voce Billing/Usage.

## Personalizzare (config.yaml)

- **motore**: `gratuito` oppure `claude`.
- **apify**: pagine da aprire per tema, punteggio minimo di pertinenza, ricerca solo su pagine recenti.
- **temi**: parole chiave, progetti collegati, `progetto_mail` (sotto quale progetto mettere il tema nella bozza automatica), numero di ricerche (`ricerche`).
- **luoghi**: città principale (Roma), secondarie (Milano), massimo di eventi in altre città per area.
- **mail**, **target**, **modulo_target**: come prima.

Le parole chiave contano molto nella modalità gratuita: sono l'unico criterio di pertinenza. Se un tema porta troppi eventi fuori tema, rendi le parole chiave più specifiche o alza `punteggio_minimo`. Se ne porta pochi, aggiungi sinonimi.

## Limiti da conoscere

- L'estrazione con regole sbaglia più spesso di un'intelligenza artificiale, soprattutto sulle pagine di giornale o con impaginazioni insolite. Gli eventi vanno verificati dal link: nel flusso del venerdì lo fa ChatGPT, ma la rilettura finale resta necessaria.
- Le fonti fisse (`fonti` in config.yaml) funzionano solo con il motore `claude`.
- LinkedIn, Facebook, YouTube e simili vengono saltati.
- **Privacy**: il modulo target cerca nomi di aziende e persone nei programmi pubblici degli eventi. Usa solo dati professionali pubblici e registra il trattamento secondo le regole interne di I-Com sul GDPR.

## Eventi seguibili online (dal 18 novembre 2026)

Per ogni evento lo script indica se si può seguire online:
- **in presenza e online**: c'è una sede e la pagina annuncia diretta streaming, web TV, YouTube, Zoom/Teams, formato ibrido o collegamento da remoto;
- **solo online**: webinar o evento senza sede fisica;
- vuoto: la pagina non lo dice (non vuol dire che non ci sia la diretta).

L'indicazione compare nella riga della mail dopo l'orario, nella colonna "Online" dell'Excel e come etichetta nel sito.
Gli eventi già in archivio vengono controllati automaticamente alla prima esecuzione normale.
Per ricontrollarli tutti: `python3 monitor.py --solo-excel --controlla-online`


## Filtro anti-rumore (20 novembre 2026)

Le 93 voci della ricerca Google eliminate sono state usate come esempi negativi per un filtro che scarta,
da qualsiasi fonte: titoli generici ("News", "Eventi per data", "2026"); articoli di testate e blog;
pagine elenco invece della scheda dell'evento; indirizzi da articolo (/notizie/, /comunicati/, /2026/11/…);
titoli da notizia ("nasce", "prevede", "interviene"…); voci in cui la data scritta nel titolo non coincide
con quella estratta; eventi organizzati da I-Com. Sugli esempi ne blocca 70 su 93, senza scartare eventi
validi delle fonti fisse. Nel registro le voci escluse compaiono come "scartato (motivo)".
Per lanciare la ricerca con un doppio clic: `avvia_ricerca.command`.

## Soggetti monitorati: solo presenze reali (20 novembre 2026)

Una presenza viene registrata solo se la pagina è un evento e non un articolo (testate, comunicati,
blog, pagine "articles"). Per gli altri rappresentanti dell'azienda serve una persona con nome e cognome
e un ruolo professionale (manager, direttore, responsabile, engineer…): la semplice citazione
dell'azienda non basta più. Le presenze vecchie che non rispettavano queste regole sono state tolte.
Copie precedenti: `monitor_prima_soggetti.py`, `monitor_prima_soggetti.db`.

## Togliere o correggere i link dal sito (20 novembre 2026)

Nel sito MeE, accanto a ogni evento e a ogni presenza dei soggetti monitorati, ci sono due pulsanti:
- **modifica link**: sostituisce il link con quello giusto (per esempio la pagina ufficiale dell'evento);
- **togli**: elimina la voce. Il link finisce nella tabella `link_esclusi` dell'archivio e la ricerca
  automatica non lo ripropone più.
Copie precedenti: `monitor_prima_link.py`, `sito_prima_link.py`, `sito/index_prima_link.html`.

## Nuove fonti istituzionali (20 novembre 2026)

Aggiunte alle fonti fisse di `config.yaml`: **ARERA**, **MIMIT**, **Assolombarda** e **Osservatori Digital Innovation del
Politecnico di Milano**. Sono lette ogni giorno come le altre, senza usare Apify. Per adattarsi a questi siti lo script ora:
- legge anche le date in numeri ("22/10/2025", "Dal 10/12/2026 Al 11/12/2026");
- assegna l'anno giusto alle date senza anno lette a fine anno ("15 Gen" letto a dicembre = gennaio successivo);
- segue i link di pagina "Successivi 12 elementi »".

Per controllare che ogni fonte venga letta, senza toccare archivio, Excel e mail: `python3 prova_fonti.py`
(il risultato è anche in `prova_fonti.txt`). Una fonte "DA CONTROLLARE" va sospesa con `attiva: false`.
Le fonti valutate e scartate sono elencate come commento in fondo alle fonti di `config.yaml`.
Copie precedenti: `monitor_prima_fonti.py`, `config_prima_fonti.yaml`, `README_prima_fonti.md`.
