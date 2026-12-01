# Kildefiler

Brukes bare for å bygge startdatasettet og `index.html` på nytt. Til vanlig redigerer du `statbank.xlsx` eller bruker appen.

- `data.py` – startdatasettet med kilder. `python3 data.py .` lager `statbank.xlsx` og `data.json`.
- `index.template.html` – appen uten innebygde data.
- `build.py` – setter `data.json` inn i malen og skriver `index.html`.
