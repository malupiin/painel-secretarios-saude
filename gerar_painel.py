"""Monta o site estático (GitHub Pages): site/index.html + site/dados.json + site/secretarios_saude.xlsx.
Rode depois de consolidar.py."""
import shutil
from pathlib import Path

base = Path(__file__).parent
(base / "site").mkdir(exist_ok=True)
shutil.copy(base / "painel_template.html", base / "site" / "index.html")
(base / "site" / ".nojekyll").touch()
print("site/ pronto:", sorted(p.name for p in (base / "site").iterdir()))
