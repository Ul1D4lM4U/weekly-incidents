import pytest
from report import FIELDS, date, pd, run, sample


def test_balance(tmp_path):
    src, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    sample(src)
    m = run(src, out, date(2026, 3, 2))
    assert m == {
        "origen": 13,
        "cuarentena": 6,
        "fuera": 1,
        "semana": 6,
        "abierto": 3,
        "cerrado": 2,
        "otros": 1,
        "media_horas": 14,
    }
    sheets = pd.read_excel(out, sheet_name=None)
    assert len(pd.read_excel(src)) == sum(
        len(sheets[s]) for s in ("Cuarentena", "Fuera", "Semana")
    )
    assert sheets["Semana"].ticket.is_unique
    assert sheets["Categorias"].cantidad.tolist() == [3, 2, 1]
    assert sheets["Resumen"].iloc[0].media_horas == (4 + 24) / 2
    assert sum(m[k] for k in ("abierto", "cerrado", "otros")) == len(sheets["Semana"])


def test_empty(tmp_path):
    src, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    pd.DataFrame(columns=FIELDS).to_excel(src, index=False)
    assert run(src, out, date(2026, 3, 2))["semana"] == 0
    with pytest.raises(ValueError):
        run(src, out, date(2026, 3, 3))
