# Lesing og trening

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
