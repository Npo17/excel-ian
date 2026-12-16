from pathlib import Path

here = Path(__file__).parent
src = (here / "src.html").read_text(encoding="utf-8")
engine = (here / "engine.js").read_text(encoding="utf-8")
(here / "index.html").write_text(src.replace("/*ENGINE*/", engine), encoding="utf-8")
print("index.html listo")
