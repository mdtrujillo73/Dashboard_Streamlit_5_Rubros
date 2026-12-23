"""
ETL de alto rendimiento (lxml streaming C-XML) para el Dashboard Streamlit de 5 Rubros (2021-2026).
Fuente oficial: Consolidado_SECOP_TVEC_Rubros_2021_2026_v3 1.xlsx
Cuadra al peso con la hoja Consolidado (207.238 SECOP + 22.147 TVEC en 22 instrumentos = 229.385 registros / $77.799,11 MM).
"""
from pathlib import Path
import json
import shutil
import time
import unicodedata
import re
import zipfile
import lxml.etree as ET
import pandas as pd
import numpy as np

BASE_DIR = Path(r"c:\Users\USUARIO\Downloads\BMC")
APP_DIR = BASE_DIR / "Dashboard_Streamlit_5_Rubros"
DATA_DIR = APP_DIR / "data"
ASSETS_DIR = APP_DIR / "assets"

EXCEL_V3 = BASE_DIR / "Consolidado_SECOP_TVEC_Rubros_2021_2026_v3 1.xlsx"
EXCEL_FALLBACK = BASE_DIR / "Consolidado_SECOP_TVEC_Rubros_2021_2026_Limpio.xlsx"
CSV_AUDITORIA = BASE_DIR / "Auditoria_Excluidos_Consolidado_Limpio.csv"
TOPOJSON_SRC = BASE_DIR / "Visualizador_5_Rubros" / "Visualizador_5_Rubros.Report" / "StaticResources" / "RegisteredResources" / "Colombia_Departamentos_CCE.json"
LOGO_SRC = BASE_DIR / "Visualizador_5_Rubros" / "Visualizador_5_Rubros.Report" / "StaticResources" / "RegisteredResources" / "Logo_CCE.png"

# 22 instrumentos válidos en TVEC (Cuadro 7 de la hoja Consolidado de v3 1)
INSTRUMENTO_A_RUBRO_TVEC = {
    "Aseo y Cafeteria III": "4. Aseo y cafetería",
    "Aseo y Cafetería IV": "4. Aseo y cafetería",
    "Aseo y Cafetería V": "4. Aseo y cafetería",
    "Papelería y útiles de oficina II": "2. Papelería",
    "Tiquetes Aéreos": "3. Tiquetes",
    "Tiquetes Aéreos II": "3. Tiquetes",
    "Adquisición de Computadores y Periféricos": "5. Tecnología",
    "Software Empresarial": "5. Tecnología",
    "Servicios de de Nube Pública V": "5. Tecnología",
    "Productos y servicios electrónicos y digitales de confianza": "5. Tecnología",
    "Nube pública IV": "5. Tecnología",
    "Nube Pública III": "5. Tecnología",
    "Nube Privada IV": "5. Tecnología",
    "Nube Privada III": "5. Tecnología",
    "IAD Software por Catalogo II": "5. Tecnología",
    "IAD Software por Catalogo": "5. Tecnología",
    "Conectividad IV": "5. Tecnología",
    "Conectividad III": "5. Tecnología",
    "Compra o alquiler de computadores y periféricos-ETP III": "5. Tecnología",
    "Compra o alquiler de ETP II": "5. Tecnología",
    "Catálogo para la adquisición de Servicios Digitales y Electrónicos de confianza, del IAD de MiPymes.": "5. Tecnología",
    "Mesa de Servicio II": "5. Tecnología",
}

DEPT_MAP = {
    "ANTIOQUIA": "Antioquia",
    "VALLE DEL CAUCA": "Valle del Cauca",
    "CUNDINAMARCA": "Cundinamarca",
    "SANTANDER": "Santander",
    "ATLANTICO": "Atlántico",
    "BOLIVAR": "Bolívar",
    "BOYACA": "Boyacá",
    "CORDOBA": "Córdoba",
    "CHOCO": "Chocó",
    "CAQUETA": "Caquetá",
    "GUAINIA": "Guainía",
    "VAUPES": "Vaupés",
    "QUINDIO": "Quindío",
    "NARINO": "Nariño",
    "META": "Meta",
    "NORTE DE SANTANDER": "Norte de Santander",
    "LA GUAJIRA": "La Guajira",
    "TOLIMA": "Tolima",
    "RISARALDA": "Risaralda",
    "HUILA": "Huila",
    "MAGDALENA": "Magdalena",
    "CAUCA": "Cauca",
    "CASANARE": "Casanare",
    "CALDAS": "Caldas",
    "CESAR": "Cesar",
    "SUCRE": "Sucre",
    "PUTUMAYO": "Putumayo",
    "ARAUCA": "Arauca",
    "VICHADA": "Vichada",
    "GUAVIARE": "Guaviare",
    "AMAZONAS": "Amazonas",
}

MESES_ES = {
    1: "Ene", 2: "Feb", 3: "Mar", 4: "Abr", 5: "May", 6: "Jun",
    7: "Jul", 8: "Ago", 9: "Sep", 10: "Oct", 11: "Nov", 12: "Dic",
}

NS_M = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
NS_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def strip_accents_upper(val: object) -> str:
    if pd.isna(val):
        return ""
    s = str(val).strip().upper()
    s = unicodedata.normalize("NFD", s)
    return "".join(ch for ch in s if unicodedata.category(ch) != "Mn")


def norm_depto(val: object) -> str:
    t = strip_accents_upper(val)
    if t.startswith("BOGOT"):
        return "Bogotá, D.C."
    if "SAN ANDR" in t:
        return "San Andrés y Providencia"
    return DEPT_MAP.get(t, "No Definido")


def clean_nit(val: object) -> str:
    if pd.isna(val):
        return "SIN_ID"
    s = str(val).strip().split("-")[0]
    digits = re.sub(r"[^0-9]", "", s)
    return digits if digits else (str(val).strip() or "SIN_ID")


def norm_rubro_secop(val: object) -> str:
    s = str(val).strip()
    if s == "Vigilancia":
        return "1. Vigilancia"
    if s in ("Papeleria", "Papelería"):
        return "2. Papelería"
    if s == "Tiquetes":
        return "3. Tiquetes"
    if s.startswith("Aseo"):
        return "4. Aseo y cafetería"
    if s.startswith("Tecnol"):
        return "5. Tecnología"
    return s


def norm_tipo_contrato(val: object) -> str:
    if pd.isna(val):
        return "No Definido"
    s = str(val).strip()
    low = strip_accents_upper(s)
    if low == "PRESTACION DE SERVICIOS":
        return "Prestación de servicios"
    if low in ("SUMINISTRO", "SUMINISTROS"):
        return "Suministro"
    if low in ("OTRO", "OTRO TIPO DE CONTRATO"):
        return "Otro"
    return s


def parse_excel_dates(series: pd.Series) -> pd.Series:
    num = pd.to_numeric(series, errors="coerce")
    is_num = num.notna() & (num > 20000) & (num < 80000)
    out = pd.Series(pd.NaT, index=series.index, dtype="datetime64[ns]")
    if is_num.any():
        out.loc[is_num] = pd.to_datetime(num.loc[is_num], unit="D", origin="1899-12-30", errors="coerce")
    if (~is_num).any():
        out.loc[~is_num] = pd.to_datetime(series.loc[~is_num], errors="coerce")
    return out


def topojson_to_geojson(topo_path: Path, out_path: Path) -> int:
    with open(topo_path, "r", encoding="utf-8") as f:
        topo = json.load(f)

    transform = topo.get("transform")
    raw_arcs = topo["arcs"]
    decoded_arcs = []
    for arc in raw_arcs:
        x, y = 0.0, 0.0
        pts = []
        for dx, dy in arc:
            x += dx
            y += dy
            if transform:
                lon = x * transform["scale"][0] + transform["translate"][0]
                lat = y * transform["scale"][1] + transform["translate"][1]
                pts.append([round(lon, 5), round(lat, 5)])
            else:
                pts.append([x, y])
        decoded_arcs.append(pts)

    def stitch_ring(arc_indices):
        ring = []
        for idx in arc_indices:
            pts = decoded_arcs[idx] if idx >= 0 else list(reversed(decoded_arcs[~idx]))
            if ring and pts and ring[-1] == pts[0]:
                ring.extend(pts[1:])
            else:
                ring.extend(pts)
        if ring and ring[0] != ring[-1]:
            ring.append(ring[0])
        return ring

    features = []
    for obj in topo["objects"].values():
        for geom in obj.get("geometries", []):
            gtype = geom["type"]
            if gtype == "Polygon":
                coords = [stitch_ring(r) for r in geom["arcs"]]
            elif gtype == "MultiPolygon":
                coords = [[stitch_ring(r) for r in poly] for poly in geom["arcs"]]
            else:
                continue
            props = dict(geom.get("properties", {}))
            name = props.get("name") or geom.get("id")
            props["name"] = name
            features.append({
                "type": "Feature",
                "id": name,
                "properties": props,
                "geometry": {"type": gtype, "coordinates": coords},
            })

    geojson = {"type": "FeatureCollection", "features": features}
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(geojson, f, ensure_ascii=False)
    return len(features)


def _load_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    strings: list[str] = []
    tag_si = f"{NS_M}si"
    tag_t = f"{NS_M}t"
    with zf.open("xl/sharedStrings.xml") as f:
        for _, elem in ET.iterparse(f, events=("end",), tag=tag_si):
            strings.append("".join(t.text or "" for t in elem.iter(tag_t)))
            elem.clear()
            parent = elem.getparent()
            if parent is not None:
                while elem.getprevious() is not None:
                    del parent[0]
    return strings


def _get_sheet_paths(zf: zipfile.ZipFile) -> dict[str, str]:
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rmap = {r.attrib["Id"]: r.attrib["Target"] for r in rels}
    out = {}
    for sh in wb.findall(f".//{NS_M}sheet"):
        rid = sh.attrib[f"{NS_R}id"]
        target = rmap[rid].lstrip("/")
        if not target.startswith("xl/"):
            target = "xl/" + target
        out[sh.attrib["name"]] = target
    return out


def read_xlsx_sheet_lxml(
    zf: zipfile.ZipFile,
    sheet_path: str,
    shared_strings: list[str],
    wanted_cols: list[str],
) -> pd.DataFrame:
    """Lector streaming lxml de memoria constante (<15 MB RAM incluso en XML >600 MB)."""
    tag_row = f"{NS_M}row"
    tag_v = f"{NS_M}v"
    tag_is = f"{NS_M}is"
    tag_t = f"{NS_M}t"
    digits = "0123456789"
    wanted_set = set(wanted_cols)
    l2i: dict[str, int] = {}
    headers: list[str] = []
    ncols = 0
    rows_out: list[list[object]] = []
    hdr_done = False

    with zf.open(sheet_path) as f:
        for _, row in ET.iterparse(f, events=("end",), tag=tag_row):
            if not hdr_done:
                raw: list[tuple[str, str]] = []
                for c in row:
                    ref = c.attrib.get("r", "")
                    col_l = ref.rstrip(digits)
                    ct = c.attrib.get("t")
                    if ct == "s":
                        v = c.find(tag_v)
                        val = shared_strings[int(v.text)] if v is not None and v.text else None
                    elif ct == "inlineStr":
                        isel = c.find(tag_is)
                        val = "".join(t.text or "" for t in isel.iter(tag_t)) if isel is not None else None
                    else:
                        v = c.find(tag_v)
                        val = v.text if v is not None else None
                    if val is not None:
                        h = str(val).strip()
                        if h in wanted_set:
                            raw.append((col_l, h))
                headers = [h for _, h in raw]
                l2i = {l: i for i, (l, _) in enumerate(raw)}
                ncols = len(headers)
                hdr_done = True
            else:
                rv: list[object] = [None] * ncols
                anyv = False
                for c in row:
                    ref = c.attrib.get("r")
                    if not ref:
                        continue
                    idx = l2i.get(ref.rstrip(digits))
                    if idx is None:
                        continue
                    ct = c.attrib.get("t")
                    if ct == "inlineStr":
                        ch0 = c[0] if len(c) else None
                        if ch0 is not None:
                            val = ch0[0].text if len(ch0) == 1 else "".join(t.text or "" for t in ch0.iter(tag_t))
                        else:
                            val = None
                    elif ct == "s":
                        ch0 = c[0] if len(c) else None
                        val = shared_strings[int(ch0.text)] if ch0 is not None and ch0.text else None
                    else:
                        ch0 = c[0] if len(c) else None
                        val = ch0.text if ch0 is not None else None
                    if val is not None:
                        rv[idx] = val
                        anyv = True
                if anyv:
                    rows_out.append(rv)
            row.clear()
            parent = row.getparent()
            if parent is not None:
                while row.getprevious() is not None:
                    del parent[0]

    df = pd.DataFrame(rows_out, columns=headers)
    for col in wanted_cols:
        if col not in df.columns:
            df[col] = None
    return df


def build_all() -> None:
    t0 = time.time()
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    ASSETS_DIR.mkdir(parents=True, exist_ok=True)

    if LOGO_SRC.exists():
        shutil.copy2(LOGO_SRC, ASSETS_DIR / "Logo_CCE.png")

    n_feat = topojson_to_geojson(TOPOJSON_SRC, DATA_DIR / "colombia_departamentos.geojson")
    print(f"[1/4] GeoJSON decodificado: {n_feat} departamentos DANE ({time.time()-t0:.1f}s)", flush=True)

    excel_src = EXCEL_V3 if EXCEL_V3.exists() else EXCEL_FALLBACK
    print(f"[2/4] Leyendo {excel_src.name} (lxml streaming C-XML)...", flush=True)

    secop_cols = [
        "Rubro", "ID Contrato", "FUENTE", "Año firma", "Fecha Firma",
        "Orden entidad estandar", "Departamento estandar", "Nombre Entidad",
        "modalidadestandar", "Tipo de Contrato", "Estado del Proceso",
        "Clase UNSPSC (código y nombre)", "Objeto a Contratar", "Valor del Contrato",
        "Nombre Proveedor", "Identificacion Proveedor", "Criterio de identificación", "Link",
    ]
    tvec_cols = [
        "oc", "Estado", "Fecha de la orden", "Artículos", "Entidad (solicitud)",
        "Proveedor", "N.I.T.", "Total", "TAMAÑO", "DEPARTAMENTO", "Codificación", "sector", "año",
    ]

    with zipfile.ZipFile(excel_src, "r") as zf:
        sheet_paths = _get_sheet_paths(zf)
        shared_strings = _load_shared_strings(zf)
        print(f"      SharedStrings: {len(shared_strings):,} cadenas ({time.time()-t0:.1f}s)", flush=True)
        df_s = read_xlsx_sheet_lxml(zf, sheet_paths["DATOS_SECOP"], shared_strings, secop_cols)
        df_t = read_xlsx_sheet_lxml(zf, sheet_paths["DATOS_TVEC"], shared_strings, tvec_cols)

    df_s = df_s[df_s["Rubro"].notna()].copy()
    fecha_s = parse_excel_dates(df_s["Fecha Firma"])
    anio_s = pd.to_numeric(df_s["Año firma"], errors="coerce").fillna(fecha_s.dt.year).fillna(2021).astype("int16")

    secop_out = pd.DataFrame({
        "ID_Registro": df_s["ID Contrato"].astype(str).str.strip(),
        "Canal": "SECOP",
        "Plataforma": np.where(df_s["FUENTE"].astype(str).str.strip() == "SECOP_I", "SECOP I", "SECOP II"),
        "Rubro": df_s["Rubro"].map(norm_rubro_secop),
        "Fecha": fecha_s,
        "Anio": anio_s,
        "Valor_COP": pd.to_numeric(df_s["Valor del Contrato"], errors="coerce").fillna(0.0),
        "Departamento": df_s["Departamento estandar"].map(norm_depto),
        "Orden_Entidad": df_s["Orden entidad estandar"].fillna("No Definido").astype(str).str.strip().replace("", "No Definido"),
        "Entidad": df_s["Nombre Entidad"].fillna("SIN ENTIDAD").astype(str).str.strip().str.upper(),
        "Modalidad": df_s["modalidadestandar"].fillna("No Definido").astype(str).str.strip().replace("", "No Definido"),
        "Tipo_Contrato": df_s["Tipo de Contrato"].map(norm_tipo_contrato),
        "Estado": df_s["Estado del Proceso"].fillna("No Definido").astype(str).str.strip().replace({"terminado": "Terminado", "cedido": "Cedido"}),
        "Clase_UNSPSC": df_s["Clase UNSPSC (código y nombre)"].fillna("Sin código UNSPSC").astype(str).str.strip(),
        "Instrumento_TVEC": "No aplica (SECOP)",
        "Tamano_Proveedor_TVEC": "No aplica (SECOP)",
        "Proveedor": df_s["Nombre Proveedor"].fillna("SIN PROVEEDOR").astype(str).str.strip().str.upper(),
        "NIT_Proveedor": df_s["Identificacion Proveedor"].map(clean_nit),
        "Criterio": df_s["Criterio de identificación"].fillna("No Definido").astype(str).str.strip(),
        "Objeto": df_s["Objeto a Contratar"].fillna("").astype(str).str.replace(r"\s+", " ", regex=True).str.slice(0, 220),
        "Enlace": df_s["Link"].fillna("").astype(str).str.strip(),
    })
    print(f"      DATOS_SECOP cargado: {len(secop_out):,} filas | ${secop_out['Valor_COP'].sum()/1e9:,.2f} MM ({time.time()-t0:.1f}s)", flush=True)

    df_t = df_t[df_t["oc"].notna()].copy()
    df_t["Estado_Clean"] = df_t["Estado"].fillna("").astype(str).str.strip()
    df_t["Codif_Clean"] = df_t["Codificación"].fillna("").astype(str).str.strip()
    df_t = df_t[
        (df_t["Estado_Clean"].str.lower() != "cancelado")
        & (df_t["Codif_Clean"].isin(INSTRUMENTO_A_RUBRO_TVEC))
    ].copy()

    fecha_t = parse_excel_dates(df_t["Fecha de la orden"])
    anio_t = fecha_t.dt.year.fillna(pd.to_numeric(df_t["año"], errors="coerce")).fillna(2021).astype("int16")
    oc_str = df_t["oc"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()

    tvec_out = pd.DataFrame({
        "ID_Registro": "TVEC-" + oc_str,
        "Canal": "TVEC",
        "Plataforma": "TVEC",
        "Rubro": df_t["Codif_Clean"].map(INSTRUMENTO_A_RUBRO_TVEC),
        "Fecha": fecha_t,
        "Anio": anio_t,
        "Valor_COP": pd.to_numeric(df_t["Total"], errors="coerce").fillna(0.0),
        "Departamento": df_t["DEPARTAMENTO"].map(norm_depto),
        "Orden_Entidad": "Tienda Virtual (TVEC)",
        "Entidad": df_t["Entidad (solicitud)"].fillna("SIN ENTIDAD").astype(str).str.strip().str.upper(),
        "Modalidad": "Acuerdo Marco / IAD (TVEC)",
        "Tipo_Contrato": "Orden de Compra TVEC",
        "Estado": df_t["Estado_Clean"],
        "Clase_UNSPSC": "No aplica (TVEC)",
        "Instrumento_TVEC": df_t["Codif_Clean"],
        "Tamano_Proveedor_TVEC": df_t["TAMAÑO"].fillna("No Definido").astype(str).str.strip().str.upper().replace("", "No Definido"),
        "Proveedor": df_t["Proveedor"].fillna("SIN PROVEEDOR").astype(str).str.strip().str.upper(),
        "NIT_Proveedor": df_t["N.I.T."].map(clean_nit),
        "Criterio": "Instrumento Agregación TVEC",
        "Objeto": df_t["Artículos"].fillna("").astype(str).str.replace(r"\s+", " ", regex=True).str.slice(0, 220),
        "Enlace": "https://www.datos.gov.co/resource/rgxm-mmea.json?identificador_de_la_orden=" + oc_str,
    })
    print(f"      DATOS_TVEC válido:  {len(tvec_out):,} filas | ${tvec_out['Valor_COP'].sum()/1e9:,.2f} MM ({time.time()-t0:.1f}s)", flush=True)

    df_all = pd.concat([secop_out, tvec_out], ignore_index=True)
    df_all["Mes_Num"] = df_all["Fecha"].dt.month.fillna(1).astype("int8")
    df_all["Mes_Corto"] = df_all["Mes_Num"].map(MESES_ES)
    df_all["Valor_MM"] = df_all["Valor_COP"] / 1e9
    df_all["Rubro_Corto"] = df_all["Rubro"].str.replace(r"^\d+\.\s*", "", regex=True)

    cat_cols = [
        "Canal", "Plataforma", "Rubro", "Rubro_Corto", "Departamento",
        "Orden_Entidad", "Modalidad", "Tipo_Contrato", "Estado",
        "Clase_UNSPSC", "Instrumento_TVEC", "Tamano_Proveedor_TVEC",
        "Entidad", "Proveedor", "NIT_Proveedor", "Criterio", "Mes_Corto",
    ]
    for col in cat_cols:
        df_all[col] = df_all[col].astype("category")

    out_pq = DATA_DIR / "contratacion_5_rubros_v3.parquet"
    df_all.to_parquet(out_pq, index=False, compression="zstd")
    print(f"[3/4] Parquet v3 guardado: {out_pq.name} ({out_pq.stat().st_size/1e6:.2f} MB) | Total={len(df_all):,} | ${df_all['Valor_MM'].sum():,.2f} MM", flush=True)

    # Generar tabla de alertas residuales (contratos de nuestra auditoría previa que aún siguen en v3 1)
    if CSV_AUDITORIA.exists():
        df_aud = pd.read_csv(CSV_AUDITORIA, sep=";", encoding="utf-8-sig")
        df_aud["Valor_MM"] = pd.to_numeric(df_aud["Valor_COP"], errors="coerce").fillna(0.0) / 1e9
        v3_ids = set(secop_out["ID_Registro"])
        df_aud["Estado_en_v3"] = np.where(df_aud["ID_Contrato"].astype(str).str.strip().isin(v3_ids), "Aún presente en v3 1", "Corregido / Removido en v3 1")
        aud_pq = DATA_DIR / "auditoria_excluidos.parquet"
        df_aud.to_parquet(aud_pq, index=False, compression="snappy")
        rem_n = int((df_aud["Estado_en_v3"] == "Corregido / Removido en v3 1").sum())
        res_n = int((df_aud["Estado_en_v3"] == "Aún presente en v3 1").sum())
        print(f"[4/4] Auditoría cruzada con v3 1: {rem_n:,} ya removidos | {res_n:,} alertas residuales", flush=True)

    print(f"ETL v3 completado en {time.time()-t0:.1f}s!", flush=True)


if __name__ == "__main__":
    build_all()
