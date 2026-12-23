# Barneapper

Statisk nettsted for GitHub Pages: to glosebøker (7–9 og 10–12 år) og en hockeyapp. Fremgang lagres i nettleseren på barnets enhet (localStorage). Ingen server.

## Innhold som oppdateres
- `data/niva-a.json` – gloser og historier for 7–9 år (Gloseboka 7–9).
- `data/niva-b.json` – gloser og historier for 10–12 år (Gloseboka 10–12).

Format: `{"lists":[…],"stories":[…]}`
- Liste: `{"id":"auto-ÅÅÅÅ-MM-DD","name":"Dagens gloser: <tema> (<dag>. <måned>)","auto":true,"words":[{"no":"hund","en":"dog"}]}`
- Historie: `{"id":"auto-ÅÅÅÅ-MM-DD-1","title":"…","auto":true,"paras":["…"]}`
- I avsnitt markeres ord som `[engelsk|norsk]`. `[`, `]` og `|` brukes ikke ellers.
- Flere riktige svar skilles med `/`: `"rubber/eraser"`.
- Nye elementer legges først. Maks 14 `auto`-lister og 20 `auto`-historier per fil; eldste `auto` fjernes. Elementer uten `"auto":true` røres aldri.

## Mat og lager
`mat/` er familiens matplan. Siden inneholder ingen data. Den henter og lagrer i et privat Google-regneark via et Apps Script, og adressen og nøkkelen ligger bare i delingslenken, aldri i repoet.
Strekkoder leses på telefonen med zxing-wasm (`mat/skann/`), og ukjente koder slås opp i Open Food Facts. Skriptet ligger i `mat/Kode.gs`, uten nøkkelen.
En barnelenke (kolonnen Kode i arket Personer, `barn-…`) gir lesing av Uka, avkrysning av egne gjøremål, antall i lageret og nye varer på handlelista. Slett koden for å stenge den.

Familiekalenderen ligger i arkene Kalender, Personer og Kalenderlenker, og sendes bare til telefoner som har fått den egne kalenderkoden (`KODE` i skriptet). Kalenderlenker (iCal) hentes av skriptet og sendes aldri til telefonen.
