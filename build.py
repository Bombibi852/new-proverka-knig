"""Сборка автономной версии без загрузки зависимостей."""
import base64
import html
import json
from pathlib import Path

root = Path(__file__).resolve().parent
src = root / "src"


def read(name):
    return (src / name).read_text(encoding="utf-8")


def build():
    fonts = [
        base64.b64encode((src / f"LiberationSans-{weight}.ttf").read_bytes()).decode()
        for weight in ("Regular", "Bold")
    ]
    scripts = ("app", "export", "style", "print", "labels", "intake")
    app = "\n".join(read(f"{name}.js") for name in scripts)
    libraries = ";\n".join(read(f"{name}.js") for name in ("xlsx", "ff", "jspdf"))
    licenses = "SheetJS CE 0.20.3, fflate 0.8.2, jsPDF 4.2.0, Liberation Sans\n"
    licenses += "\n".join(read(name) for name in ("xlic", "fflic", "pdflic", "fonts-license"))
    page = read("ui.html")
    for marker, content in [
        ("LABELS_TEMPLATE", read("labels.html")),
        ("INTAKE_TEMPLATE", read("intake.html")),
        ("LICENSES", html.escape(licenses)),
        ("<script>APP</script>", "<script>" + app.replace("FONT_DATA", json.dumps(fonts)) + "</script>"),
        ("ENGINE", read("engine.js")),
        ("<script>LIBS", "<script>" + libraries),
    ]:
        if page.count(marker) != 1:
            raise ValueError(f"Проверьте шаблон {marker}")
        page = page.replace(marker, content)
    for output in ("Sverka-1.3.1.html", "windows/index.html"):
        (root / output).write_bytes(page.encode("utf-8"))


if __name__ == "__main__":
    build()
