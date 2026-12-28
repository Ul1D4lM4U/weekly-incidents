from base64 import b64encode
from datetime import date, timedelta
from pathlib import Path
from tempfile import TemporaryDirectory
import pandas as pd
from flask import Flask, render_template, request, send_file
from report import run

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 5 * 1024 * 1024
sample = Path(__file__).parent / "docs/input.xlsx"


@app.get("/ejemplo.xlsx")
def example():
    return send_file(sample, as_attachment=True)


@app.errorhandler(413)
def large(e):
    return render_template(
        "index.html", error="El envío supera los 5 MB.", start="2026-03-02"
    ), 413


@app.route("/", methods=["GET", "POST"])
def home():
    start = request.form.get("start", "2026-03-02")

    def invalid(msg):
        return render_template("index.html", start=start, error=msg), 400

    try:
        monday = date.fromisoformat(start)
        sunday = monday + timedelta(days=6)
        if monday.weekday():
            raise ValueError()
    except (ValueError, OverflowError):
        return invalid("Elegí un lunes como inicio de semana.")
    with TemporaryDirectory() as tmp:
        src = sample
        upload = request.files.get("file")
        if upload:
            src = Path(tmp) / "input.xlsx"
            upload.save(src)
        out = Path(tmp) / "report.xlsx"
        try:
            metrics = run(src, out, monday)
            sheets = pd.read_excel(
                out,
                sheet_name=["Categorias", "Cuarentena", "Semana"],
                keep_default_na=False,
            )
        except Exception:
            return invalid(
                "Revisá el Excel y la fecha. Usá las columnas del ejemplo en la primera hoja."
            )
        week = sheets["Semana"]
        days = []
        for i, day in enumerate(["Lun", "Mar", "Mié", "Jue", "Vie", "Sáb", "Dom"]):
            stamp = monday + timedelta(days=i)
            counts = week.loc[
                pd.to_datetime(week.alta).dt.date == stamp, "estado"
            ].value_counts()
            values = [int(counts.get(k, 0)) for k in ("abierto", "cerrado", "otros")]
            days.append((f"{day} {stamp.day}", sum(values), values))
        return render_template(
            "index.html",
            days=days,
            peak=max([1] + [d[1] for d in days]),
            rejected=sheets["Cuarentena"].to_dict("records"),
            start=start,
            period=f"{monday:%d/%m} — {sunday:%d/%m/%Y}",
            name=upload.filename if upload else "Pizzería La Última Porción · Demo",
            m=metrics,
            categories=sheets["Categorias"].values.tolist(),
            errors=sheets["Cuarentena"].motivo.value_counts().items(),
            data=b64encode(out.read_bytes()).decode(),
        )


if __name__ == "__main__":
    app.run(port=5181)
