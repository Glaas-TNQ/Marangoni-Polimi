# Metodo · Slide da materiale

Guida operativa per trasformare materiale didattico (markdown, documenti, brief) in presentazioni HTML proiettabili, fondate su ricerca aggiornata.

**Scope.** Si applica a deck educativi/formativi rivolti a un'audience professionale, in cui le slide servono come supporto visivo a uno speaker — non come dispense autonome né come note studio.

---

## 1 · Principi non negoziabili

### 1.1 La slide è per il pubblico, sempre

Tutto il testo che finisce sulla slide viene proiettato e letto. Niente "aggancio in aula", "domandate al pubblico", "fermatevi qui", "raccontate questa storia". Le note allo speaker, se servono, vanno in `<aside class="notes">` di Reveal.js (Speaker View, tasto `S`) — mai sul corpo della slide.

**Test rapido.** Se quello che hai scritto in un box inizia con un verbo all'imperativo rivolto a chi parla ("Aprite…", "Chiedete…", "Mostrate…"), è una nota speaker. Riformulalo in terza persona/descrittivo, oppure rimuovilo.

### 1.2 Densità narrativa prima della densità numerica

Una slide non è un foglio Excel. Il numero serve a confermare un'affermazione, non a sostituirla. L'ordine corretto è:

```
LEAD NARRATIVO (cosa sta succedendo, in italiano umano)
  → NUMERO/DATO (la prova)
    → IMPLICAZIONE (cosa significa per chi ascolta)
```

Non viceversa.

### 1.3 Una slide piena non è una slide buona

Se una slide ha più di 5-6 unità informative (bullet, righe di tabella, card), il pubblico smette di leggere. Tagliare è un atto di rispetto, non di pigrizia.

### 1.4 I dati hanno una data e una fonte

Ogni stat ha una `.source` in calce con nome ricerca + anno (idealmente mese). Niente "secondo studi recenti". Se il dato è del 2023, va detto: il pubblico saprà valutarlo.

### 1.5 Conserva sempre l'originale

Quando l'audience o l'angolazione cambia, crea un file `_v2` affiancato. Mai sovrascrivere. La v1 resta come reference e backup.

---

## 2 · Workflow in 6 fasi

### Fase 1 · Audience-fit del materiale di partenza

Prima di una riga di codice:

- **Chi ascolterà?** Studenti, team interno, decision-maker, clienti. Sono mondi diversi.
- **Cosa deve uscire dall'aula?** Una decisione, una to-do list, una nuova mappa mentale, una vendita interna.
- **Quale è il livello tecnico atteso?** Calibra esempi, gergo, riferimenti culturali.
- **Quanto tempo c'è?** 100 minuti = 28-34 slide è il punto dolce. Più di 40, lo speaker corre.

Se il materiale è scritto per un'audience diversa, **non riscriverlo riga per riga**: crea una v2 con riposizionamento netto (audience, esempi, lessico, casi studio).

### Fase 2 · Ricerca dati aggiornati (Tavily MCP, sub-agent paralleli)

I dati invecchiano in mesi, non in anni — soprattutto su AI, social, comportamenti generazionali.

**Pattern operativo:**
- 3-5 sub-agent paralleli (`Agent` tool, `run_in_background: true`), uno per topic ortogonale
- Ogni agent ha 5-8 query Tavily, un range temporale esplicito (es. "Q1-Q2 2026"), un format di output strutturato (`STAT: numero | DETTAGLIO: contesto | FONTE: chi, quando`)
- Tetto a 400-450 parole per agent → niente fluff, solo dati grezzi
- Specifica **cosa già sai** (per evitare duplicati) e **cosa cerchi di nuovo**

**Briefing-tipo per un sub-agent:**

```
Sei un research assistant. Oggi è [DATA]. Raccogli dati freschi
(Q1-Q2 anno corrente prioritari) per una presentazione su [TEMA]
per [AUDIENCE/CONTESTO].

Usa mcp__tavily__tavily_search. Query:
1. "..."
2. "..."
…

Per ogni dato: numero esatto, contesto preciso, fonte, data.
Formato: STAT: [n] | DETTAGLIO: [contesto] | FONTE: [chi, quando]

Privilegia [marzo-maggio 2026] dove possibile. Limita 450 parole,
no narrativa.
```

**Anti-pattern.** Mai chiedere a un sub-agent di "scrivere la slide". Solo dati. La narrazione la costruisci tu integrando.

### Fase 3 · Markdown v2 (se l'audience è cambiata)

Prima del HTML, struttura il contenuto in markdown:
- Una sezione per slide, con `## SLIDE n - Titolo`
- Bullet semplici, tabelle dove serve
- Box ricorrenti per pattern (es. `### Cosa significa per [audience]`)
- Fonti inline dopo ogni dato
- In coda: appunti di regia per il docente (timing, momenti interattivi, materiali da preparare)

Il markdown è la singola fonte di verità del contenuto. L'HTML è "solo" la sua resa.

### Fase 4 · Build HTML/Reveal.js

**Stack di riferimento:**
- Reveal.js 5.1.0 da CDN
- Slide fissa 1920×1080
- `tokens.css` esterno per design system (palette, scale tipografiche, spaziature)
- Font: DM Serif Display (display) + Inter (body) + JetBrains Mono (mono/meta)
- Sharp corners di default; radii solo per chip/input

**Chrome per ogni slide:**
- `chrome-top`: crest brand + sezione corrente (etichetta mono)
- `chrome-bot`: parte/sezione + `N° XXX / YYY`
- `body-wrap`: container flex centrato verticalmente

**Palette ad alto contrasto:**
- `paper` (#F4F0E8), `paper-2`, `paper-3` — sfondi principali
- `ink` (#131110), `ink-2`, `ink-mute` — testo
- `rosso` (#8C2A1F) come accent, **mai come background pieno di slide intere**

### Fase 5 · Trasformazione narrativa

Per ogni slide stat-heavy:
1. Aggiungi un **lead-narrative** o **pull-quote-inline** in apertura
2. Riduci la lista di dati ai 3-5 più forti
3. Sotto i dati, una **for-team-box** (o equivalente) con l'implicazione operativa per l'audience

**Niente speaker-notes-mascherate-da-callout.** Se vuoi che lo speaker abbia un copione, mettilo in `<aside class="notes">` (Reveal Speaker View).

### Fase 6 · QA visivo

Apri in browser, vai in **Overview mode** (`O` su Reveal) e scorri tutte le slide. Cerca:
- Slide con > 60% di spazio vuoto → arricchire o accorpare
- Testo che esce dal `body-wrap` o si sovrappone alla `chrome-bot` → ridurre font/padding o splittare in 2 slide
- Slide con background pieno saturo (rosso, ink) e testo bianco lungo → riconsiderare il colore
- Numero hero gigante senza paragrafo descrittivo accanto → aggiungere `lead-desc`

---

## 3 · Componenti CSS riutilizzabili

### `.lead-narrative` — contesto narrativo in apertura
```html
<p class="lead-narrative">
  Affermazione in italico display che inquadra il fenomeno
  prima dei numeri. <b>Massimo 2-3 righe</b>, sempre in terza
  persona o descrittivo.
</p>
```
Bordo a sinistra rosso (o oro su dark), font display italic. È **per il pubblico** — è il "perché conta" che precede il "quanto".

### `.pull-quote-inline` — citazione embedded
```html
<p class="pull-quote-inline">
  <span class="open">«</span>
  Una frase forte, idealmente breve.
  <span class="close">»</span>
  <span class="attr">Autore · Fonte · Anno</span>
</p>
```
Per dare ritmo, far respirare la slide, dare voce a una fonte esterna.

### `.for-team-box` — implicazione operativa per l'audience
```html
<div class="for-team-box">
  <div class="label">Cosa significa<br/>per il team [X]</div>
  <div class="body">
    Frase che traduce il dato in azione concreta per chi ascolta.
    <b>Sempre rivolta al "voi" come gruppo</b>, mai allo speaker.
  </div>
</div>
```
Box con bordo rosso, sfondo paper-2. È contenuto pubblico legittimo: dice all'audience "questo dato significa, per voi, questa cosa".

### `.stat-hero` — numero grande + side panel
```html
<div class="stat-hero">
  <div>
    <div class="eyebrow">Etichetta micro</div>
    <div class="num">XX<span class="unit">%</span></div>
    <p class="lead-desc">Paragrafo che contestualizza il numero.</p>
  </div>
  <div class="side">
    <p class="lab">Sotto-etichetta italica.</p>
    <ul>
      <li><span class="yr">Anno</span><span>Dato breve</span></li>
      …
    </ul>
    <div class="source">Fonte · anno</div>
  </div>
</div>
```
Per dati hero. Mai oltre 5-6 voci nella side ul, mai font num > 280px (perché esce dal viewport).

### `.brand-grid` + `.brand-card` — case study
```html
<div class="brand-grid">
  <div class="brand-card">
    <div class="b-name">Nome</div>
    <div class="b-tag">Tag breve</div>
    <div class="b-action">Cosa hanno fatto. Massimo 3 righe.</div>
    <div class="b-result">RISULTATO<span class="small">contesto del risultato</span></div>
  </div>
  …
</div>
```
3-4 card max. Più di 4 e l'occhio rinuncia.

### `.cmp` — confronto 3 colonne
Per "tre logiche", "tre approcci", "tre layer". Una colonna può avere classe `rosso-c` per evidenziare l'opzione preferita/critica.

### Modificatori sfondo slide
- `.slide` — paper (default)
- `.slide.cream` — paper-2
- `.slide.paper3` — paper-3 (near-white)
- `.slide.dark` — ink (per section divider, cover, closing)
- `.slide.rosso` — **da usare con estrema cautela**: solo per slide con poco testo (cover, divider). Per slide contenutose è illeggibile.

---

## 4 · Anti-pattern da evitare

| Anti-pattern | Sintomo | Fix |
|---|---|---|
| **Slide a fondo rosso pieno con testo bianco lungo** | Testo illeggibile, affatica la lettura | Sfondo paper/cream con rosso solo come accento |
| **Slide con un solo numero gigante e nient'altro** | Spazio vuoto, lo speaker non sa cosa dire | Aggiungi `lead-desc` con contesto + side panel con 3-4 voci storiche |
| **Lista di 8+ bullet equipotenti** | L'occhio rimbalza, niente gerarchia | Riduci a 3-5, evidenzia il più importante con accent rosso |
| **Tabelle con 10+ righe** | Out of viewport, font shrinking | Splitta in 2 slide o riduci colonne |
| **Quote-slide con `height:100%`** | Contenuto sottostante esce dal viewport | Usa blockquote flat con margin, niente full-height |
| **"Aggancio in aula" / "Domandate al pubblico" in box visibile** | Note speaker proiettate | `<aside class="notes">` di Reveal, o eliminare |
| **Stat-hero con `align-items: end` e padding-bottom sulla side** | Numero in basso, lista in mezzo, disallineamento | `align-items: center`, niente padding-bottom sulla side |
| **Numero hero > 280px** | Esce dal viewport o spinge il resto fuori | Cap a 240-260px, scala l'unit di conseguenza |
| **Testo che si sovrappone alla `chrome-bot`** | Footer illeggibile | Riduci font/padding del body, o splitta in 2 slide |
| **Roadmap/tabella con 12+ righe** | Overflow garantito | Splitta sempre in 2 slide tematiche |

---

## 5 · Loop di iterazione

Dopo il primo render, il pattern di feedback più frequente è uno di questi:

1. **"Troppi numeri, troppo simile a uno spreadsheet"** → Fase 5 (trasformazione narrativa). Aggiungere `lead-narrative` e `pull-quote-inline`, ridurre liste, alzare il "perché conta".
2. **"Slide vuote / troppo spazio bianco"** → Rilanciare sub-agent Tavily mirati sui temi della slide, arricchire con micro-storie o esempi concreti.
3. **"Sfondi rossi illeggibili / sovrapposizioni"** → Audit visivo in Overview mode, riconvertire `slide.rosso` a `cream`/`paper3` per slide content-heavy.
4. **"Manca un caso specifico del settore X"** → Sub-agent dedicato su quel settore con 2025-2026 priority.

**Regola d'oro dell'iterazione.** Mai cambiare il design system tokens (`tokens.css`) per fixare un singolo problema. Se una slide non funziona, è il contenuto/layout di quella slide che va aggiustato.

---

## 6 · Checklist pre-consegna

- [ ] Tutte le slide hanno chrome-top + chrome-bot coerenti (numerazione corretta `N° XXX / YYY`)
- [ ] Nessuna slide eccede il viewport (Overview mode in browser)
- [ ] Nessuna `.slide.rosso` con paragrafi lunghi
- [ ] Nessun "Aggancio in aula" / istruzione allo speaker in box visibile
- [ ] Ogni dato ha una `.source` con anno
- [ ] Cover, divider di sezione e closing usano sfondi `dark` (consistenza)
- [ ] Counter di slide (`N° / total`) coerente fra `chrome-bot` e numero effettivo
- [ ] Tempo lettura plausibile vs durata target (2-4 min/slide per slide content-heavy, 30s-1min per divider/cover)
- [ ] Markdown v2 e HTML v2 affiancati ai v1 (originali intatti)
- [ ] Apertura in Chrome a 1920×1080 (Reveal scale 1.0), verificare tipografia e spaziature

---

## 7 · Output finale atteso

Per ogni progetto:

```
project_dir/
├── tokens.css                          # design system condiviso
├── MODULO_X_originale.md               # materiale di partenza (intoccato)
├── MODULO_X_originale.html             # eventuale render v1
├── MODULO_X_v2.md                      # markdown riposizionato
├── MODULO_X_presentation_v2.html       # render finale proiettabile
└── METODO_slide_da_materiale.md        # questo documento
```

L'HTML finale è **self-contained** (solo CDN per Reveal + Google Fonts, niente bundler), apre con doppio-click in qualsiasi browser, va in fullscreen con `F`, Speaker View con `S`, Overview con `O`.

---

## 8 · Riferimenti

- Reveal.js docs: <https://revealjs.com/>
- Anatomia del design system locale: vedi `tokens.css` nel project_dir
- Pattern speaker-friendly per slide narrative: questo documento, sez. 1.1 e 1.2
