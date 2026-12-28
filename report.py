import argparse
from datetime import date, timedelta

import pandas as pd
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

FIELDS = ["ticket", "categoria", "estado", "alta", "cierre"]
STATES = {
    "nuevo": "abierto",
    "pendiente": "abierto",
    "en curso": "abierto",
    "abierto": "abierto",
    "cerrado": "cerrado",
    "resuelto": "cerrado",
    "cancelado": "otros",
}


def sample(path):
    rows = [
        ["T01", "Pizza fría", " Nuevo ", "2026-03-07", ""],
        ["t01 ", "Pizza fría", "cerrado", "2026-03-02", "2026-03-05"],
        ["T02", "Faltó la fainá", "Resuelto", "2026-03-03 08:00", "2026-03-03 12:00"],
        ["T03", "pizza fría", "pendiente", "2026-03-08", ""],
        ["T04", "Pedido cruzado", "Cancelado", "2026-03-06", ""],
        ["T05", "Pizza fría", "Cerrado", "2026-03-07", ""],
        ["T06", "Pizza fría", "Nuevo", "03/04/26", ""],
        ["", "Pizza fría", "Nuevo", "2026-03-04", ""],
        ["T07", "Pedido cruzado", "Nuevo", "2026-03-09", ""],
        ["T08", "Faltó la fainá", "cerrado", "2026-03-06", "2026-03-07"],
        ["T09", "Pedido cruzado", "cerrado", "2026-03-06", "2026-03-04"],
        ["T10", "Pizza fría", "escalado", "2026-03-04", ""],
        ["T05", "Pizza fría", "En curso", "2026-03-07", ""],
    ]
    save(path, {"Entrada": pd.DataFrame(rows, columns=FIELDS)})


def save(path, sheets):
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for name, data in sheets.items():
            data.to_excel(writer, sheet_name=name, index=False)
            ws = writer.sheets[name]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for i, col in enumerate(ws.columns, 1):
                ws.column_dimensions[get_column_letter(i)].width = min(
                    60, max(len(str(cell.value)) for cell in col) + 5
                )
                for cell in col:
                    if cell.data_type == "f":
                        cell.data_type = "s"
                col[0].fill = PatternFill("solid", fgColor="164E47")
                col[0].font = Font(color="FFFFFF", bold=True)


def run(src, out, start):
    if start.weekday() != 0:
        raise ValueError("Usá un lunes")
    if src.resolve() == out.resolve():
        raise ValueError("Elegí otro destino")
    raw = pd.read_excel(src, dtype=str, keep_default_na=False)
    if set(FIELDS) - set(raw):
        raise ValueError("Se requieren " + ", ".join(FIELDS))
    df = raw[FIELDS].apply(lambda s: s.str.strip().str.replace(r"\s+", " ", regex=True))
    df.ticket = df.ticket.str.upper()
    df.categoria = df.categoria.str.capitalize()
    df.estado = df.estado.str.lower().map(STATES)
    errors = pd.Series("", index=df.index, dtype=str)

    def flag(mask, msg):
        errors.loc[mask & errors.eq("")] = msg

    flag(df.ticket.eq("") | df.categoria.eq(""), "faltan campos")
    flag(df.estado.isna(), "estado desconocido")
    for key in ["alta", "cierre"]:
        s = df[key]
        parsed = pd.to_datetime(
            s.where(s.str.fullmatch(r"\d{4}-\d\d-\d\d([ T]\d\d:\d\d(:\d\d)?)?")),
            format="ISO8601",
            errors="coerce",
        )
        flag(parsed.isna() & (s.ne("") | (key == "alta")), "fecha inválida")
        df[key] = parsed
    flag(
        (df.cierre < df.alta)
        | (df.estado.eq("cerrado") & df.cierre.isna())
        | (df.estado.eq("abierto") & df.cierre.notna()),
        "cierre incoherente",
    )
    valid = df[errors.eq("")]
    errors.loc[valid.index[valid.ticket.duplicated()]] = "duplicado"
    clean = df[errors.eq("")].copy()
    within = clean.alta.between(
        pd.Timestamp(start), pd.Timestamp(start + timedelta(days=7)), inclusive="left"
    )
    week = clean[within].copy()
    week["horas"] = ((week.cierre - week.alta).dt.total_seconds() / 3600).where(
        week.estado.eq("cerrado")
    )
    rejected = raw.loc[errors.ne(""), FIELDS].assign(motivo=errors[errors.ne("")])
    counts = week.estado.value_counts()
    metrics = dict(
        origen=len(raw),
        cuarentena=len(rejected),
        fuera=int((~within).sum()),
        semana=len(week),
        **{k: int(counts.get(k, 0)) for k in ["abierto", "cerrado", "otros"]},
        media_horas=float(week.horas.mean()),
    )
    if len(raw) != len(rejected) + len(clean) or sum(counts) != len(week):
        raise RuntimeError("Descuadre")
    save(
        out,
        {
            "Resumen": pd.DataFrame([dict(lunes=start, **metrics)]),
            "Categorias": week.categoria.value_counts().reset_index(name="cantidad"),
            "Semana": week,
            "Fuera": clean[~within],
            "Cuarentena": rejected,
        },
    )
    print(metrics)
    print(rejected.motivo.value_counts().to_string())
    return metrics


if __name__ == "__main__":
    from pathlib import Path

    p = argparse.ArgumentParser()
    p.add_argument("entrada", type=Path)
    p.add_argument("salida", type=Path)
    p.add_argument("lunes", type=date.fromisoformat)
    p.add_argument(
        "--sample", action="store_true", help="Genera un Excel ficticio nuevo"
    )
    a = p.parse_args()
    if a.sample:
        if a.entrada.exists():
            p.error("Ya existe la entrada")
        sample(a.entrada)
    run(a.entrada, a.salida, a.lunes)
