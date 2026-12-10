"""Собирает report/index.html из template.html и log.json."""
import json
import pathlib

d = pathlib.Path(__file__).resolve().parent
repo_root = d.parent.parent
out_dir = repo_root / "report"
out_dir.mkdir(parents=True, exist_ok=True)

data = json.loads((d / "log.json").read_text(encoding="utf-8"))
payload = json.dumps(data, ensure_ascii=False).replace("</", "<\\/")
html = (d / "template.html").read_text(encoding="utf-8").replace("/*DATA*/", payload)

out_file = out_dir / "index.html"
out_file.write_text(html, encoding="utf-8")
print("ok", out_file, len(html))
