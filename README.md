# NetworkedGame4LayerSolutions

Interactive decision framework for choosing online services for multiplayer Unity games, made for the master's thesis *Comparison of Online Services for Game Development* (Prague University of Economics and Business, 2026).

The page recommends one solution per layer of the online stack (real-time networking, transport and relay, server hosting, backend services), with alternatives. The ranking uses weights for the chosen project type (from AHP pairwise comparisons) and scores from 0 to 3 in nine evaluation dimensions. Optional filters remove solutions that do not support what a project needs.

## Files
- `index.html` – the page (no build step, no server code)
- `how-it-works.html` – how the framework works and the results for the example projects (thesis Section 6.3), for expert reviewers
- `data.json` – the data, exported from the thesis Excel files with `export.py`

## Updating the data
1. Change the values in the Excel files (private thesis repo).
2. Run `python export.py <Solutions.xlsx> <this folder> <Cost model.xlsx>` (weights, scores, filters, costs, compatibility and transport options come from Solutions.xlsx; revenue assumptions and relay costs from Cost model.xlsx).
3. Commit and push `data.json`. GitHub Pages updates the page; the code does not change.

## Running locally
Open the folder with a small web server, for example `python -m http.server`, and go to `http://localhost:8000`. Opening `index.html` directly as a file does not load `data.json` in most browsers.
