"""Cruce de la bajada de stock (Twins) contra el FUDA (producción y stock del sistema).

Se compara, por fecha y por código, la cantidad de cartones, las unidades y los kg de la bajada contra los del FUDA.
El FUDA no trae el código de caja ni las fechas de faena y vencimiento, por eso el cruce es por código y no por cartón.

Reglas:
- Los estados (E, PA, D, S, 104...) no se comparan: la bajada y el FUDA los informan en momentos distintos.
- Alcance USA: el destino indicado (por defecto KOSHER USA), en ambos archivos.
- Alcance Israel: descripciones con NETO, OZUL, T BONE VEAL o GRASA SALADA, en ambos archivos.
- El FUDA informa los pesos con 2 decimales y la bajada con 3: la tolerancia es de 0,005 kg por cartón (más 0,01 kg).
- Fecha de cruce: se prueba la fecha de sistema (FechaSys) y la fecha de producción de la bajada, y se usa la que menos
  diferencias deja. La pantalla informa cuál se usó.
- Los códigos de menudencia (FD6...) y la grasa salada no están en el FUDA: se listan como «no verificables», no como error.
"""
import re

import numpy as np
import pandas as pd

PALABRAS_ISRAEL = ("NETO", "OZUL", "T BONE VEAL", "GRASA SALADA")
FACTOR = 100000
TOL_KG_POR_CARTON = 0.005
TOL_KG_BASE = 0.01
MAX_FILAS = 300

ALIAS = {   # clave -> nombres posibles de columna (minúsculas, sin espacios ni símbolos)
    "cod": ["codigo"],
    "desc": ["mercdescripcion", "descripcion"],
    "destino": ["destino"],
    "grupo": ["grupomercaderia"],
    "estado": ["estado"],
    "codbars": ["codbars", "codbar", "codbarcaja"],
    "prod": ["fechaproduccion", "fecha"],
    "sys": ["fechasys"],
    "units": ["units", "cantidad", "unidades"],
    "cartons": ["cartons", "carton", "unidad", "cajas"],
    "neto": ["pesoneto", "psoneto", "peso", "kg"],
    "bruto": ["pesobruto", "kgbruto"],
}
ETIQUETA_FECHA = {"sys": "fecha de sistema (FechaSys)", "prod": "fecha de producción"}


def _k(c):
    return re.sub(r"[^a-z0-9]", "", str(c).lower())


def _dias(s):
    """Fechas como datetime: acepta fechas de Excel, texto dd/mm/aaaa y números aaaammdd."""
    if pd.api.types.is_datetime64_any_dtype(s):
        return s.dt.normalize()
    n = pd.to_numeric(s, errors="coerce")
    if s.notna().any() and n.notna().sum() >= 0.9 * s.notna().sum():
        if n.median() > 1e7:
            return pd.to_datetime(n.astype("Int64").astype(str), format="%Y%m%d", errors="coerce").dt.normalize()
        return pd.to_datetime(n, unit="D", origin="1899-12-30", errors="coerce").dt.normalize()
    return pd.to_datetime(s, dayfirst=True, errors="coerce").dt.normalize()


def _txt(df, col):
    if not col:
        return pd.Series("", index=df.index)
    return df[col].fillna("").astype(str).str.strip()


def _codbar(s):
    return s.str.replace(r"\.0$", "", regex=True)


# ------------------------------------------------------------------ lectura
def leer_fuda(stream):
    """Lee el FUDA. El libro puede traer otras hojas (por ejemplo tablas dinámicas): usa la que tiene los datos."""
    xl = pd.ExcelFile(stream)
    for hoja in xl.sheet_names:
        df = xl.parse(hoja)
        cols = {_k(c) for c in df.columns}
        if {"codigo", "fechasys", "peso"} <= cols and ({"unidad", "unidades"} & cols):
            return df
    raise ValueError("No parece un FUDA: no se encontró una hoja con las columnas Codigo, Unidad, Peso y Fecha Sys.")


def normalizar(df, rol):
    """Unifica una bajada ('bajada') o un FUDA ('fuda') a las mismas columnas."""
    cols = {_k(c): c for c in df.columns}
    m = {k: next((cols[a] for a in al if a in cols), None) for k, al in ALIAS.items()}
    faltan = []
    if not m["cod"]:
        faltan.append("Codigo")
    if not m["neto"]:
        faltan.append("Peso")
    if rol == "fuda" and not m["sys"]:
        faltan.append("Fecha Sys")
    if rol == "bajada" and not (m["prod"] or m["sys"]):
        faltan.append("Fecha / FechaProduccion")
    if faltan:
        raise ValueError(f"Al {'FUDA' if rol == 'fuda' else 'archivo de bajada'} le faltan las columnas: " + ", ".join(faltan))
    num = lambda c: pd.to_numeric(df[c], errors="coerce") if c else pd.Series(np.nan, index=df.index)
    out = pd.DataFrame({
        "cod": _txt(df, m["cod"]).str.upper(),
        "desc": _txt(df, m["desc"]),
        "destino": _txt(df, m["destino"]).str.upper(),
        "grupo": _txt(df, m["grupo"]).str.upper(),
        "estado": _txt(df, m["estado"]).str.upper().str.replace(r"\.0$", "", regex=True),
        "codbars": _codbar(_txt(df, m["codbars"])),
        "prod": _dias(df[m["prod"]]) if m["prod"] else pd.NaT,
        "sys": _dias(df[m["sys"]]) if m["sys"] else pd.NaT,
        "units": num(m["units"]),
        "cartons": num(m["cartons"]).fillna(0) if m["cartons"] else 1.0,
        "neto": num(m["neto"]).fillna(0),
        "bruto": num(m["bruto"]),
    })
    out = out[~out["cod"].isin(["", "NAN", "NONE"])].copy()
    notas = []
    if rol == "bajada" and len(out):
        if out["cartons"].sum() > 0 and out["neto"].sum() / out["cartons"].sum() > 1000:
            out["neto"] /= FACTOR
            out["bruto"] /= FACTOR
            notas.append(f"Los pesos de la bajada venían multiplicados por 100.000; se dividieron para el cruce.")
        if out["units"].notna().any() and out["units"].median() > 5000:
            out["units"] /= FACTOR
    out.attrs["destino_presente"] = bool(m["destino"])
    return out, notas


# ------------------------------------------------------------------ comparación
def _no_verificable(cod, desc, grupo):
    """Familias que el FUDA no trae: menudencias (FD6...), grasa salada."""
    return grupo == "MENUDENCIA" or cod.startswith("FD6") or "GRASA" in desc.upper()


def _fmt_dia(d):
    return pd.Timestamp(d).strftime("%d/%m/%Y")


def _comparar(B, F, Fall, key):
    dias = sorted(F["sys"].dropna().unique())
    Bk = B[B[key].isin(dias)]
    fuera = int(B.loc[~B[key].isin(dias), "cartons"].sum())
    por_dia = {d: int(Bk.loc[Bk[key] == d, "cartons"].sum()) for d in dias}
    sin_bajada = [d for d in dias if por_dia[d] == 0]

    gb = Bk.groupby([key, "cod"]).agg(desc=("desc", "first"), grupo=("grupo", "first"), cb=("cartons", "sum"),
                                      ub=("units", "sum"), kb=("neto", "sum"), bb=("bruto", "sum"))
    gf = F.groupby(["sys", "cod"]).agg(descf=("desc", "first"), cf=("cartons", "sum"), uf=("units", "sum"),
                                       kf=("neto", "sum"))
    gb.index.names = gf.index.names = ["dia", "cod"]
    t = gb.join(gf, how="outer").reset_index()
    en_b, en_f = t["cb"].notna(), t["cf"].notna()
    t["desc"] = t["desc"].fillna(t["descf"]).fillna("")
    t["grupo"] = t["grupo"].fillna("")
    for c in ("cb", "cf", "kb", "kf"):
        t[c] = t[c].fillna(0.0)
    usa_units = bool(B["units"].notna().any() and F["units"].notna().any())
    tol = TOL_KG_POR_CARTON * np.maximum(t["cb"], t["cf"]) + TOL_KG_BASE
    ambos = en_b & en_f

    nota_peso = None
    kb_cmp = t["kb"]
    if ambos.any() and B["bruto"].notna().any():
        ok_neto = ((t["kb"] - t["kf"]).abs() <= tol)[ambos].mean()
        ok_bruto = ((t["bb"].fillna(0) - t["kf"]).abs() <= tol)[ambos].mean()
        if ok_neto < 0.5 and ok_bruto >= 0.8:
            kb_cmp = t["bb"].fillna(0)
            nota_peso = "Los pesos del FUDA coinciden con el peso bruto de la bajada, no con el neto; se comparó contra el bruto."
    t["kbc"] = kb_cmp

    est = {}
    for (d, c, e), v in F.groupby(["sys", "cod", "estado"])["cartons"].sum().items():
        est.setdefault((d, c), {})[e or "(vacío)"] = int(v)
    cods_f = {c: sorted({x for x in g["destino"] if x}) for c, g in Fall.groupby("cod")}

    filas, no_verif = [], []
    for i, r in t.iterrows():
        cod, e = r["cod"], est.get((r["dia"], r["cod"]), {})
        base = {"dia": _fmt_dia(r["dia"]), "cod": cod, "desc": r["desc"], "cb": int(r["cb"]), "cf": int(r["cf"]),
                "ub": (None if not usa_units or pd.isna(r["ub"]) else float(r["ub"])),
                "uf": (None if not usa_units or pd.isna(r["uf"]) else float(r["uf"])),
                "kb": float(r["kbc"]), "kf": float(r["kf"]), "dkg": float(r["kbc"] - r["kf"]),
                "estados": " · ".join(f"{k} {v}" for k, v in sorted(e.items()))}
        if en_b[i] and not en_f[i]:
            if cod in cods_f:
                otros = ", ".join(cods_f[cod]) or "sin destino"
                motivo = f"Está en el FUDA con otro destino ({otros}) o en otra fecha"
            elif _no_verificable(cod, r["desc"], r["grupo"]):
                no_verif.append({"cod": cod, "desc": r["desc"], "cartones": int(r["cb"])})
                continue
            else:
                motivo = "No figura en el FUDA"
            filas.append({**base, "motivo": motivo})
        elif en_f[i] and not en_b[i]:
            filas.append({**base, "motivo": "No figura en la bajada"})
        else:
            motivos = []
            dc = int(r["cf"] - r["cb"])
            if dc:
                txt = f"Cartones: la bajada tiene {int(r['cb'])} y el FUDA {int(r['cf'])}"
                if dc > 0 and e.get("D", 0) == dc:
                    txt += " (la diferencia coincide con los cartones en estado D del FUDA)"
                motivos.append(txt)
            if usa_units and not pd.isna(r["ub"]) and not pd.isna(r["uf"]) and round(r["ub"]) != round(r["uf"]):
                motivos.append("Unidades distintas")
            if abs(r["kbc"] - r["kf"]) > tol[i]:
                motivos.append("Kg distintos")
            if motivos:
                filas.append({**base, "motivo": "; ".join(motivos)})

    comp = t[~t["cod"].isin([n["cod"] for n in no_verif])]
    return {
        "filas": filas, "no_verif": no_verif, "dias": dias, "sin_bajada": sin_bajada, "fuera": fuera,
        "n_cods": len(comp), "usa_units": usa_units, "nota_peso": nota_peso,
        "cb": int(comp["cb"].sum()), "cf": int(comp["cf"].sum()), "kb": float(comp["kbc"].sum()), "kf": float(comp["kf"].sum()),
        "score": (len(filas) + len(sin_bajada), sum(abs(f["cf"] - f["cb"]) for f in filas)),
    }


def cruzar(bajadas, fuda, alcance, destino="KOSHER USA"):
    """bajadas: lista de DataFrames (bajada de Twins tal como se leyó). fuda: DataFrame del FUDA.
    alcance: 'usa' o 'israel'. Devuelve un diccionario con el resultado del cruce."""
    partes, notas = [], []
    for df in bajadas:
        nd, nt = normalizar(df, "bajada")
        partes.append(nd)
        notas += [n for n in nt if n not in notas]
    B = pd.concat(partes, ignore_index=True)
    dup = (B["codbars"] != "") & B.duplicated("codbars", keep="first")
    if dup.sum():
        B = B[~dup]
        notas.append(f"{int(dup.sum())} cartones repetidos entre archivos (mismo CodBarS) se contaron una sola vez.")
    Fall, _ = normalizar(fuda, "fuda")

    if alcance == "usa":
        dest = destino.strip().upper()
        if not partes[0].attrs.get("destino_presente"):
            raise ValueError("La bajada no trae la columna Destino; no se puede delimitar el informe USA.")
        B, F = B[B["destino"] == dest], Fall[Fall["destino"] == dest]
        titulo = "Informe USA"
        if B.empty:
            raise ValueError(f"La bajada no tiene registros con destino «{destino}».")
        if F.empty:
            raise ValueError(f"El FUDA no tiene registros con destino «{destino}».")
    else:
        regla = lambda s: s.str.upper().map(lambda x: any(p in x for p in PALABRAS_ISRAEL))
        B, F = B[regla(B["desc"])], Fall[regla(Fall["desc"])]
        titulo = "Informe Israel"
        if B.empty:
            raise ValueError("La bajada no tiene productos de Israel (NETO, OZUL, T BONE VEAL o GRASA SALADA).")
        if F.empty:
            raise ValueError("El FUDA no tiene productos de Israel (NETO, OZUL, T BONE VEAL o GRASA SALADA).")
    if F["sys"].isna().all():
        raise ValueError("No se pudo leer la columna Fecha Sys del FUDA.")

    claves = [k for k in ("sys", "prod") if B[k].notna().any()]
    mejor, clave = None, None
    for k in claves:
        r = _comparar(B, F, Fall, k)
        if mejor is None or r["score"] < mejor["score"]:
            mejor, clave = r, k
    r = mejor
    if r["nota_peso"]:
        notas.append(r["nota_peso"])
    dias_txt = ", ".join(_fmt_dia(d) for d in r["dias"])
    notas.insert(0, f"Fecha usada para cruzar: {ETIQUETA_FECHA[clave]}. Fechas del FUDA: {dias_txt}.")
    if r["fuera"]:
        notas.append(f"{r['fuera']} cartones de la bajada son de otras fechas y no se cruzaron.")
    notas.append("Tolerancia de peso: 0,005 kg por cartón, porque el FUDA informa los pesos con 2 decimales. "
                 "No se comparan los estados.")
    if r["sin_bajada"]:
        fb = B[clave].dropna()
        notas.append("La bajada no trae cartones de " + ", ".join(_fmt_dia(d) for d in r["sin_bajada"]) +
                     (f" (sus fechas van del {_fmt_dia(fb.min())} al {_fmt_dia(fb.max())})." if len(fb) else "."))
    n_prob = len(r["filas"]) + len(r["sin_bajada"])
    return {"titulo": titulo, "ok": n_prob == 0, "filas": r["filas"], "no_verif": r["no_verif"],
            "sin_bajada": [_fmt_dia(d) for d in r["sin_bajada"]], "notas": notas, "usa_units": r["usa_units"],
            "n_cods": r["n_cods"], "n_dif": len(r["filas"]), "cb": r["cb"], "cf": r["cf"], "kb": r["kb"], "kf": r["kf"]}
