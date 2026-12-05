from datetime import datetime
import io, requests, openpyxl, numpy as np, pandas as pd, streamlit as st
from scipy.stats import poisson

st.set_page_config(page_title="Motor Cuantitativo de Fútbol", layout="wide")
st.title("⚽ Motor de Análisis Cuantitativo de Fútbol")

if "jornada" not in st.session_state:
    st.session_state.jornada = []

LIGAS_WEB = {
    "Premier League (Inglaterra)": "eng.1",
    "Championship (Inglaterra)": "eng.2",
    "LaLiga (España)": "esp.1",
    "Serie A (Italia)": "ita.1",
    "Bundesliga (Alemania)": "ger.1",
    "Ligue 1 (Francia)": "fra.1",
    "Liga MX (México)": "mex.1",
    "Liga Expansión MX (México)": "mex.2",
    "UEFA Champions League": "uefa.champions",
    "UEFA Europa League": "uefa.europa",
    "Eredivisie (Países Bajos)": "ned.1",
    "Primeira Liga (Portugal)": "por.1",
    "MLS (EE.UU. / Canadá)": "usa.1",
}


def descargar_y_procesar_liga(slug):
    url = "https://" + "site" + "." + "api" + "." + "espn" + "." + "com/apis/v2/sports/soccer/" + slug + "/standings"
    resp = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=15)
    resp.raise_for_status()
    data = resp.json()
    entries = [e for ch in data.get("children", []) for e in ch.get("standings", {}).get("entries", [])]
    filas_local, filas_visita, pj_max = [], [], 1
    for idx_pos, item in enumerate(entries, start=1):
        eq = item["team"]["displayName"]; tid = item["team"]["id"]
        stats = {s["name"]: s.get("value", 0) for s in item["stats"]}
        pj = max(stats.get("gamesPlayed", 1), 1)
        pj_max = max(pj_max, int(pj))
        pts = stats.get("points", 0)
        gf_tot = stats.get("pointsFor", pj * 1.3)
        gc_tot = stats.get("pointsAgainst", pj * 1.3)
        gf_l, ga_l = round((gf_tot / pj) * 1.12, 2), round((gc_tot / pj) * 0.90, 2)
        gf_v, ga_v = round((gf_tot / pj) * 0.88, 2), round((gc_tot / pj) * 1.10, 2)
        ppg = pts / pj
        jer = 1 if ppg >= 1.75 else (-1 if ppg <= 0.90 else 0)
        rac = 1 if (gf_tot / pj) >= 1.15 else 0
        filas_local.append([eq, gf_l, ga_l, 4.5, 4.0, round(3.1+gf_l*1.1,2), round(3.2+ga_l*0.9,2), 12.0, 11.0, gf_l, ga_l, 2.0, 2.1, 11.0, 11.0, jer, rac, idx_pos, item.get("form", "")])
        filas_visita.append([eq, gf_v, ga_v, 4.0, 4.5, round(2.8+gf_v*1.0,2), round(3.4+ga_v*0.9,2), 11.0, 12.0, gf_v, ga_v, 2.3, 2.0, 11.0, 11.0, jer, rac, idx_pos, item.get("form", "")])
    cols = ["Equipo","GF_J","GC_J","TirosP_F","TirosP_C","CK_F","CK_C","Rem_F","Rem_C","xG_F","xG_C","Tarj_Prop","Tarj_Riv","Fls_Com","Fls_Rec","JERARQUIA","RACHA_GOL","POS","FORM"]
    ids_map = {item["team"]["displayName"]: item["team"]["id"] for item in entries}
    st.session_state["ids_equipos"] = ids_map
    st.session_state["slug_actual"] = slug
    return pd.DataFrame(filas_local, columns=cols), pd.DataFrame(filas_visita, columns=cols), pj_max, ids_map

st.sidebar.header("📡 Fuente de Datos")
modo = st.sidebar.radio("Selecciona cómo cargar estadísticas:", ["🌐 Descarga Automática Web (En Vivo)", "📂 Subir Archivo Excel (.xlsx / .xlsm)"])
bd_local, bd_visita, planteles = None, None, None

if modo == "🌐 Descarga Automática Web (En Vivo)":
    liga_sel = st.sidebar.selectbox("Elige la Liga", list(LIGAS_WEB.keys()))
    if st.sidebar.button("Actualizar Datos", type="primary"): pass

    try:
        bd_local, bd_visita, jj, ids_map = descargar_y_procesar_liga(LIGAS_WEB[liga_sel])
        st.sidebar.success(f"✅ {liga_sel}: {jj} jornadas procesadas")
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as w:
            bd_local.to_excel(w, sheet_name="BD_Local", index=False)
            bd_visita.to_excel(w, sheet_name="BD_Visita", index=False)
        st.sidebar.download_button("📥 Descargar Base Actualizada (.xlsx)", data=buf.getvalue(), file_name=f"Base_{liga_sel.split()[0]}.xlsx")
    except Exception as e:
        st.error(f"Error de red: {e}")
else:
    arch = st.sidebar.file_uploader("📂 Sube tu Excel (.xlsx / .xlsm)", type=["xlsx", "xlsm"])
    if arch is not None:
        bd_local = pd.read_excel(arch, sheet_name="BD_Local", skiprows=3).iloc[:20].dropna(subset=["Equipo"])
        bd_visita = pd.read_excel(arch, sheet_name="BD_Visita", skiprows=3).iloc[:20].dropna(subset=["Equipo"])
        xls = pd.ExcelFile(arch)
        if "PLANTELES" in xls.sheet_names:
            planteles = pd.read_excel(arch, sheet_name="PLANTELES")

@st.cache_data(ttl=3600)
def obtener_plantel_web(slug, team_id, nombre_eq):
    url = "https://" + "site" + "." + "api" + "." + "espn" + "." + "com/apis/site/v2/sports/soccer/" + slug + "/teams/" + str(team_id) + "?enable=roster"
    resp = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=15)
    resp.raise_for_status()
    data = resp.json()
    filas = []
    lista_ath = data.get("team", {}).get("athletes", []) or data.get("athletes", [])
    for jug in lista_ath:
        nom = jug.get("displayName", "Jugador")
        pos = jug.get("position", {}).get("abbreviation", "JUG") if isinstance(jug.get("position"), dict) else "JUG"
        edad = jug.get("age", 25)
        apps = sum(float(s.get("value", 0)) for cat in jug.get("statistics", {}).get("splits", {}).get("categories", []) for s in cat.get("stats", []) if s.get("name") == "appearances"); base_r = 6.5 + min(2.4, apps * 0.14) - (0.35 if pos == "G" and len(filas) > 0 else 0)
        if isinstance(edad, (int, float)) and 23 <= edad <= 31:
            base_r += 0.20
        rating = round(min(9.2, max(6.3, base_r)), 2)
        filas.append({"Equipo": nombre_eq, "Jugador": f"{nom} ({pos})", "Posicion": pos, "Rating": rating})
    df_p = pd.DataFrame(filas)
    if not df_p.empty:
        df_p = df_p.sort_values(by="Rating", ascending=False).reset_index(drop=True)
    return df_p
ARBITROS_DB = {
    # Premier League
    "Chris Kavanagh": 5.50, "Anthony Taylor": 4.80, "Michael Oliver": 4.65,
    "Paul Tierney": 4.40, "Simon Hooper": 4.55, "Darren England": 4.30,
    "Robert Jones": 4.25, "Andy Madley": 4.15, "Peter Bankes": 4.10,
    "Craig Pawson": 4.05, "Stuart Attwell": 3.95, "Jarred Gillett": 3.90,
    "John Brooks": 4.35, "Sam Barrott": 4.20, "Thomas Bramall": 3.85,
    # LaLiga
    "Mateu Lahoz": 5.40, "Gil Manzano": 5.30, "Hernández Hernández": 5.20,
    "Sánchez Martínez": 5.10, "Munuera Montero": 4.95, "Alberola Rojas": 4.30,
    "Díaz de Mera": 4.85, "Pulido Santana": 4.75, "Ortiz Arias": 4.60,
    "Soto Grado": 4.90, "De Burgos Bengoetxea": 4.50, "Martínez Munuera": 4.70,
    # Liga MX
    "César Arturo Ramos": 4.40, "Marco Antonio Ortiz": 5.20, "Fernando Hernández": 5.10,
    "Adonai Escobedo": 4.80, "Luis Enrique Santander": 4.60, "Víctor Cáceres": 4.70,
    "Daniel Quintero": 4.50, "Oscar Mejía": 4.45, "Katia Itzel García": 4.20, "Christian Dingert": 4.10, "Felix Zwayer": 4.55, "Daniel Siebert": 4.35, "Sascha Stegemann": 4.25, "Tobias Stieler": 4.05, "Deniz Aytekin": 4.15, "Bastian Dankert": 4.30, "Robert Schröder": 4.20
}

@st.cache_data(ttl=900)
def obtener_inteligencia_jornada(slug):
    url = "https://" + "site" + "." + "api" + "." + "espn" + "." + "com/apis/site/v2/sports/soccer/" + slug + "/scoreboard"
    try:
        resp = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=12)
        resp.raise_for_status()
        data = resp.json()
        partidos = {}
        for ev in data.get("events", []):
            ev_id = ev.get("id")
            comps = ev.get("competitions", [{}])[0]
            competitors = comps.get("competitors", [])
            if len(competitors) >= 2:
                home = next((x["team"]["displayName"] for x in competitors if x.get("homeAway") == "home"), "")
                away = next((x["team"]["displayName"] for x in competitors if x.get("homeAway") == "away"), "")
                fecha_ev = ev.get("date", "")[:10]
                partidos[f"{home} vs {away} ({fecha_ev})"] = {"id": ev_id, "local": home, "visita": away}
        return partidos
    except Exception:
        return {}

@st.cache_data(ttl=600)
def obtener_detalle_partido(slug, event_id):
    url = "https://" + "site" + "." + "api" + "." + "espn" + "." + "com/apis/site/v2/sports/soccer/" + slug + "/summary?event=" + str(event_id)
    arbitro, xi_local, xi_visita = None, [], []
    try:
        resp = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=12)
        resp.raise_for_status()
        data = resp.json()
        officials = data.get("gameInfo", {}).get("officials", [])
        if officials:
            arbitro = officials[0].get("displayName")
        for rost in data.get("rosters", []):
            ha = rost.get("homeAway")
            titulares = [p.get("athlete", {}).get("displayName") for p in rost.get("roster", []) if p.get("starter") is True]
            if ha == "home": xi_local = titulares
            elif ha == "away": xi_visita = titulares
    except Exception:
        pass
    return arbitro, xi_local, xi_visita

HIST_FILE = "historial_picks.csv"
GSHEET_URL = "https://script.google.com/macros/s/AKfycbwaLg2UultS6NWdNxOYDXRWQio8isnnOd8NNEeXQ-AxyW7F9zpRH4rgxmgfb7iLpyenqw/exec"

def leer_bitacora_nube():
    cols_std = ["Fecha", "Liga", "Partido", "Pick", "Prob", "Boleto", "Estado"]
    try:
        r = requests.get(GSHEET_URL, timeout=10)
        filas = r.json()
        if len(filas) > 1:
            df = pd.DataFrame(filas[1:], columns=[str(x).strip() for x in filas[0]])
            return df
        return pd.DataFrame(columns=cols_std)
    except Exception:
        if os.path.exists(HIST_FILE):
            return pd.read_csv(HIST_FILE)
        return pd.DataFrame(columns=cols_std)

def guardar_bitacora_nube(df_full):
    df_clean = df_full.fillna("").copy()
    df_clean.columns = [str(x).strip() for x in df_clean.columns]
    df_clean.to_csv(HIST_FILE, index=False)
    rows = [df_clean.columns.tolist()] + df_clean.astype(str).values.tolist()
    try:
        requests.post(GSHEET_URL, json={"action": "replace", "rows": rows}, timeout=12)
    except Exception:
        pass

def agregar_filas_nube(df_nuevas):
    df_act = leer_bitacora_nube()
    df_tot = pd.concat([df_act, df_nuevas], ignore_index=True) if not df_act.empty else df_nuevas
    guardar_bitacora_nube(df_tot)

if bd_local is not None and bd_visita is not None:
    equipos = bd_local.iloc[:, 0].tolist()
    st.sidebar.header("📅 Cartelera Oficial En Vivo")
    partidos_vivos = obtener_inteligencia_jornada(LIGAS_WEB[liga_sel]) if modo == "🌐 Descarga Automática Web (En Vivo)" else {}
    def_l, def_v = 0, min(1, len(equipos)-1)
    arb_detectado, xi_of_l, xi_of_v = None, [], []
    prom_arb_auto = 4.20

    if partidos_vivos:
        lista_p = ["(Selección manual de equipos)"] + list(partidos_vivos.keys())
        partido_sel = st.sidebar.selectbox("Selecciona un partido de la jornada:", lista_p)
        if partido_sel != "(Selección manual de equipos)":
            info_p = partidos_vivos[partido_sel]
            if info_p["local"] in equipos: def_l = equipos.index(info_p["local"])
            if info_p["visita"] in equipos: def_v = equipos.index(info_p["visita"])
            arb_detectado, xi_of_l, xi_of_v = obtener_detalle_partido(LIGAS_WEB[liga_sel], info_p["id"])
            if arb_detectado:
                st.sidebar.info(f"🧑‍⚖️ Árbitro oficial: **{arb_detectado}**")
                for k_arb, v_arb in ARBITROS_DB.items():
                    if k_arb.lower() in arb_detectado.lower() or arb_detectado.lower() in k_arb.lower():
                        prom_arb_auto = v_arb
                        break
            else:
                st.sidebar.caption("⏳ Designación arbitral oficial aún pendiente.")

    st.sidebar.header("⚙️ Parámetros del Partido")
    local = st.sidebar.selectbox("Equipo Local", equipos, index=def_l)
    visita = st.sidebar.selectbox("Equipo Visitante", equipos, index=def_v)
    tarj_arb = st.sidebar.number_input("Prom. Tarjetas Árbitro", value=float(prom_arb_auto), step=0.10)
    prom_liga_calc = float((bd_local.iloc[:,11].mean() + bd_local.iloc[:,12].mean() + bd_visita.iloc[:,11].mean() + bd_visita.iloc[:,12].mean()) / 2)
    tarj_lig = st.sidebar.number_input("Prom. Tarjetas Liga (Auto)", value=round(prom_liga_calc, 2), step=0.10)
    tipo = st.sidebar.selectbox("Tipo de Partido", ["Normal", "Derbi / Clásico", "Eliminación (Ida)", "Eliminación (Vuelta)"])
    st.sidebar.header("🧠 Momento y Rachas (Últimos 5)")
    opciones_racha = ["⚖️ Estable / Normal", "🔥 Racha Ganadora / Ofensiva", "🧱 Cerrojo Defensivo", "❄️ Crisis / Sequía"]
    racha_l = st.sidebar.selectbox(f"Momento {local}", opciones_racha)
    racha_v = st.sidebar.selectbox(f"Momento {visita}", opciones_racha)
    if planteles is None and modo == "🌐 Descarga Automática Web (En Vivo)":
        try:
            pl_l = obtener_plantel_web(LIGAS_WEB[liga_sel], ids_map.get(local, ""), local)
            pl_v = obtener_plantel_web(LIGAS_WEB[liga_sel], ids_map.get(visita, ""), visita)
            if not pl_l.empty or not pl_v.empty:
                planteles = pd.concat([pl_l, pl_v], ignore_index=True)
        except Exception as err_p:
            st.warning(f"No se pudieron cargar planteles: {err_p}")
    atq_xi_l, def_xi_l = 1.0, 1.0
    atq_xi_v, def_xi_v = 1.0, 1.0
    if planteles is not None:
        ce, cj, cr = planteles.columns[0], planteles.columns[1], planteles.columns[3]
        cp = planteles.columns[2] if planteles.shape[1] >= 4 else None
        st.subheader("👕 Evaluador Táctico de XI Titular (Por Línea)")
        c1, c2 = st.columns(2)
        with c1:
            jl = planteles[planteles[ce] == local]
            if not jl.empty:
                sl = st.multiselect(f"Titulares {local}", jl[cj].tolist(), default=([x for x in jl[cj].tolist() if any(n in x for n in xi_of_l)][:11] or jl[cj].tolist()[:11]))
                if sl:
                    sel_df = jl[jl[cj].isin(sl)]
                    rat_act_l, rat_id_l = sel_df[cr].mean(), jl[cr].nlargest(11).mean()
                    if cp and cp in jl.columns:
                        atq_id = jl[jl[cp].astype(str).str.contains("M|F|D", regex=True)][cr].nlargest(6).mean()
                        atq_ac = sel_df[sel_df[cp].astype(str).str.contains("M|F|D", regex=True)][cr].mean()
                        def_id = jl[jl[cp].astype(str).str.contains("D|G", regex=True)][cr].nlargest(5).mean()
                        def_ac = sel_df[sel_df[cp].astype(str).str.contains("D|G", regex=True)][cr].mean()
                        if pd.notna(atq_ac) and pd.notna(atq_id) and atq_id > 0: atq_xi_l = atq_ac / atq_id
                        if pd.notna(def_ac) and pd.notna(def_id) and def_id > 0: def_xi_l = def_ac / def_id
                    else:
                        atq_xi_l = def_xi_l = rat_act_l / rat_id_l
                    st.caption(f"XI: **{rat_act_l:.2f}**/{rat_id_l:.2f} | Ataque: **{atq_xi_l:.3f}** | Defensa: **{def_xi_l:.3f}**")
        with c2:
            jv = planteles[planteles[ce] == visita]
            if not jv.empty:
                sv = st.multiselect(f"Titulares {visita}", jv[cj].tolist(), default=([x for x in jv[cj].tolist() if any(n in x for n in xi_of_v)][:11] or jv[cj].tolist()[:11]))
                if sv:
                    sel_df_v = jv[jv[cj].isin(sv)]
                    rat_act_v, rat_id_v = sel_df_v[cr].mean(), jv[cr].nlargest(11).mean()
                    if cp and cp in jv.columns:
                        atq_id_v = jv[jv[cp].astype(str).str.contains("M|F|D", regex=True)][cr].nlargest(6).mean()
                        atq_ac_v = sel_df_v[sel_df_v[cp].astype(str).str.contains("M|F|D", regex=True)][cr].mean()
                        def_id_v = jv[jv[cp].astype(str).str.contains("D|G", regex=True)][cr].nlargest(5).mean()
                        def_ac_v = sel_df_v[sel_df_v[cp].astype(str).str.contains("D|G", regex=True)][cr].mean()
                        if pd.notna(atq_ac_v) and pd.notna(atq_id_v) and atq_id_v > 0: atq_xi_v = atq_ac_v / atq_id_v
                        if pd.notna(def_ac_v) and pd.notna(def_id_v) and def_id_v > 0: def_xi_v = def_ac_v / def_id_v
                    else:
                        atq_xi_v = def_xi_v = rat_act_v / rat_id_v
                    st.caption(f"XI: **{rat_act_v:.2f}**/{rat_id_v:.2f} | Ataque: **{atq_xi_v:.3f}** | Defensa: **{def_xi_v:.3f}**")
    rl, rv = bd_local[bd_local.iloc[:,0]==local].iloc[0], bd_visita[bd_visita.iloc[:,0]==visita].iloc[0]
    tot_eq = len(bd_local)
    pos_l = int(rl.iloc[17]) if (bd_local.shape[1] >= 18 and pd.notna(rl.iloc[17])) else (equipos.index(local) + 1)
    pos_v = int(rv.iloc[17]) if (bd_visita.shape[1] >= 18 and pd.notna(rv.iloc[17])) else (equipos.index(visita) + 1)

    def clasificar_zona(pos, total):
        pct = pos / max(total, 1)
        if pct <= 0.28: return "🟢 Zona Alta (Top)"
        elif pct <= 0.72: return "🟡 Zona Media"
        else: return "🔴 Zona Baja"

    zona_l = clasificar_zona(pos_l, tot_eq)
    zona_v = clasificar_zona(pos_v, tot_eq)
    dif_pos = pos_v - pos_l

    if "Alta" in zona_l and "Alta" in zona_v:
        etiqueta_cruce = "🔥 Duelo Directo de Zona Alta (Top vs. Top)"
        nota_cruce = "Partido parejo de alta exigencia táctica; evita hándicaps largos."
    elif "Alta" in zona_l and "Baja" in zona_v:
        etiqueta_cruce = "⚡ Desbalance: Zona Alta (Local) vs. Zona Baja (Visita)"
        nota_cruce = "Favorito claro en casa. Precaución con Over Tarjetas si el local domina la posesión."
    elif "Baja" in zona_l and "Alta" in zona_v:
        etiqueta_cruce = "🚀 Desbalance: Zona Baja (Local) vs. Zona Alta (Visita)"
        nota_cruce = "Visita superior; fuerte tendencia a córners del visitante y X2."
    elif "Baja" in zona_l and "Baja" in zona_v:
        etiqueta_cruce = "⚔️ Duelo Directo de Zona Baja (Permanencia)"
        nota_cruce = "Alta tensión y fricción; partidos cerrados donde pesan las tarjetas."
    else:
        etiqueta_cruce = f"📊 Cruce de Tabla: {zona_l} vs. {zona_v}"
        nota_cruce = f"Diferencia en tabla: {abs(dif_pos)} posiciones."

    st.info(f"**{etiqueta_cruce}** | **{local}** (#{pos_l} - {zona_l}) vs. **{visita}** (#{pos_v} - {zona_v}) — *{nota_cruce}*")
    def evaluar_alerta_racha(nombre_eq, fila_datos, sel_actual):
        form_str = str(fila_datos.iloc[18]).upper() if (len(fila_datos) >= 19 and pd.notna(fila_datos.iloc[18])) else ""
        jer_val = float(fila_datos.iloc[15]) if (len(fila_datos) >= 16 and pd.notna(fila_datos.iloc[15])) else 0
        rac_val = float(fila_datos.iloc[16]) if (len(fila_datos) >= 17 and pd.notna(fila_datos.iloc[16])) else 1
        w_cnt = form_str.count("W")
        l_cnt = form_str.count("L")
        if w_cnt >= 4 or (w_cnt >= 3 and l_cnt == 0 and len(form_str) >= 4):
            return f"🔥 **{nombre_eq}** viene en **Racha Ganadora** (`{form_str}`) — se recomienda activar `🔥 Racha Ganadora / Ofensiva`."
        elif l_cnt >= 4 or (l_cnt >= 3 and w_cnt == 0 and len(form_str) >= 4) or (jer_val == -1 and rac_val == 0):
            det = f" (`{form_str}`)" if form_str else " (Jerarquía baja + sequía)"
            return f"❄️ **{nombre_eq}** atraviesa **Crisis / Mala Racha**{det} — se recomienda activar `❄️ Crisis / Sequía`."
        elif rac_val == 0:
            return f"🧱 **{nombre_eq}** llega con **sequía / bajas en ataque** (`RACHA_GOL = 0`) — considera `🧱 Cerrojo Defensivo` o `❄️ Crisis`."
        return None

    al_l = evaluar_alerta_racha(local, rl, racha_l)
    al_v = evaluar_alerta_racha(visita, rv, racha_v)
    if al_l or al_v:
        msgs = [x for x in [al_l, al_v] if x]
        st.warning("🚨 **Radar de Rachas y Crisis Detectadas:**\n\n" + "\n\n".join(f"* {m}" for m in msgs))

    pgf_l, pga_l = bd_local.iloc[:,1].mean(), bd_local.iloc[:,2].mean()
    pgf_v, pga_v = bd_visita.iloc[:,1].mean(), bd_visita.iloc[:,2].mean()
    ptpf_l, ptpc_l = bd_local.iloc[:,3].mean(), bd_local.iloc[:,4].mean()
    ptpf_v, ptpc_v = bd_visita.iloc[:,3].mean(), bd_visita.iloc[:,4].mean()
    pxgf_l, pxgc_l = bd_local.iloc[:,9].mean(), bd_local.iloc[:,10].mean()
    pxgf_v, pxgc_v = bd_visita.iloc[:,9].mean(), bd_visita.iloc[:,10].mean()

    atq_g_l = 0.75*(rl.iloc[1]/pgf_l) + 0.15*(rl.iloc[3]/ptpf_l) + 0.10*(rl.iloc[9]/pxgf_l)
    def_g_v = 0.75*(rv.iloc[2]/pga_v) + 0.15*(rv.iloc[4]/ptpc_v) + 0.10*(rv.iloc[10]/pxgc_v)
    lg_l = atq_g_l * def_g_v * pgf_l * (atq_xi_l / max(def_xi_v, 0.75))

    atq_g_v = 0.75*(rv.iloc[1]/pgf_v) + 0.15*(rv.iloc[3]/ptpf_v) + 0.10*(rv.iloc[9]/pxgf_v)
    def_g_l = 0.75*(rl.iloc[2]/pga_l) + 0.15*(rl.iloc[4]/ptpc_l) + 0.10*(rl.iloc[10]/pxgc_l)
    lg_v = atq_g_v * def_g_l * pgf_v * (atq_xi_v / max(def_xi_l, 0.75))

    if bd_local.shape[1] >= 17:
        if rl.iloc[15]==-1 or rl.iloc[16]==0: lg_l *= 0.80
        if rv.iloc[15]==-1 or rv.iloc[16]==0: lg_v *= 0.80
    if "Alta" in zona_l and "Alta" in zona_v:
        lg_l *= 0.94
        lg_v *= 0.94
    elif "Alta" in zona_l and "Baja" in zona_v:
        lg_l *= 1.07
        lg_v *= 0.90
    elif "Baja" in zona_l and "Alta" in zona_v:
        lg_l *= 0.92
        lg_v *= 1.06
    elif "Baja" in zona_l and "Baja" in zona_v:
        lg_l *= 0.90
        lg_v *= 0.90

    if "Ganadora" in racha_l: lg_l *= 1.08
    elif "Crisis" in racha_l: lg_l *= 0.85
    if "Cerrojo" in racha_l: lg_v *= 0.84

    if "Ganadora" in racha_v: lg_v *= 1.08
    elif "Crisis" in racha_v: lg_v *= 0.85
    if "Cerrojo" in racha_v: lg_l *= 0.84
    if tipo == "Eliminación (Ida)": lg_l *= 0.86; lg_v *= 0.86
    elif tipo == "Eliminación (Vuelta)":
        lg_l *= 1.12; lg_v *= 1.12
    pck_l, pckc_l = bd_local.iloc[:,5].mean(), bd_local.iloc[:,6].mean()
    pck_v, pckc_v = bd_visita.iloc[:,5].mean(), bd_visita.iloc[:,6].mean()
    prem_l, premc_l = bd_local.iloc[:,7].mean(), bd_local.iloc[:,8].mean()
    prem_v, premc_v = bd_visita.iloc[:,7].mean(), bd_visita.iloc[:,8].mean()
    ptp_l, ptpc_l = bd_local.iloc[:,3].mean(), bd_local.iloc[:,4].mean()
    ptp_v, ptpc_v = bd_visita.iloc[:,3].mean(), bd_visita.iloc[:,4].mean()

    atq_ck_l = 0.7*(rl.iloc[5]/pck_l) + 0.2*(rl.iloc[7]/prem_l) + 0.1*(rl.iloc[3]/ptp_l)
    def_ck_v = 0.7*(rv.iloc[6]/pckc_v) + 0.2*(rv.iloc[8]/premc_v) + 0.1*(rv.iloc[4]/ptpc_v)
    mult_ck_l = 1.08 if tipo == "Derbi / Clásico" else (1.16 if tipo == "Eliminación (Vuelta)" else (1.06 if tipo == "Eliminación (Ida)" else 1.0))
    lck_l = atq_ck_l * def_ck_v * pck_l * mult_ck_l

    atq_ck_v = 0.7*(rv.iloc[5]/pck_v) + 0.2*(rv.iloc[7]/prem_v) + 0.1*(rv.iloc[3]/ptp_v)
    def_ck_l = 0.7*(rl.iloc[6]/pckc_l) + 0.2*(rl.iloc[8]/premc_l) + 0.1*(rl.iloc[4]/ptpc_l)
    jer_v = rv.iloc[15] if bd_visita.shape[1] >= 16 else 0
    mult_ck_v = 1.08 if tipo == "Derbi / Clásico" else (1.18 if (tipo == "Eliminación (Vuelta)" or jer_v == 1) else (1.06 if tipo == "Eliminación (Ida)" else 1.0))
    lck_v = atq_ck_v * def_ck_l * pck_v * mult_ck_v
    ptp_t_l, ptr_t_l = bd_local.iloc[:,11].mean(), bd_local.iloc[:,12].mean()
    ptp_t_v, ptr_t_v = bd_visita.iloc[:,11].mean(), bd_visita.iloc[:,12].mean()
    pflc_l, pflr_l = bd_local.iloc[:,13].mean(), bd_local.iloc[:,14].mean()
    pflc_v, pflr_v = bd_visita.iloc[:,13].mean(), bd_visita.iloc[:,14].mean()

    mult_t = 1.08 if "Derbi" in tipo else (1.12 if "Vuelta" in tipo else (1.08 if "Ida" in tipo else 1.0))
    fac_arb = tarj_arb / tarj_lig

    lt_l = (0.75*(rl.iloc[11]/ptp_t_l) + 0.25*(rl.iloc[13]/pflc_l)) * (0.75*(rv.iloc[12]/ptr_t_v) + 0.25*(rv.iloc[14]/pflr_v)) * ptp_t_l * fac_arb * mult_t
    lt_v = (0.75*(rv.iloc[11]/ptp_t_v) + 0.25*(rv.iloc[13]/pflc_v)) * (0.75*(rl.iloc[12]/ptr_t_l) + 0.25*(rl.iloc[14]/pflr_l)) * ptp_t_v * fac_arb * mult_t
    lt = (lt_l + lt_v) * (1.12 if ("Baja" in zona_l and "Baja" in zona_v) else 1.0)
    g = np.arange(0, 9)
    m = np.outer(poisson.pmf(g, lg_l), poisson.pmf(g, lg_v))
    p1, px, p2 = np.tril(m,-1).sum(), np.trace(m), np.triu(m,1).sum()
    po15 = 1 - (m[0,0]+m[1,0]+m[0,1])
    po25 = 1 - (m[0,0]+m[1,0]+m[0,1]+m[2,0]+m[1,1]+m[0,2])
    pbtts = 1 - (m[0,:].sum()+m[:,0].sum()-m[0,0])
    lck = lck_l + lck_v
    pcko85 = 1 - poisson.cdf(8, lck)
    pcku105 = poisson.cdf(10, lck)
    pto35 = 1 - poisson.cdf(3, lt)
    ptu55 = poisson.cdf(5, lt)

    st.divider()
    c1, c2, c3 = st.columns(3)
    c1.metric("⚽ Goles Esperados (λ)", f"{lg_l+lg_v:.2f}", f"{local}: {lg_l:.2f} | {visita}: {lg_v:.2f}")
    c2.metric("🚩 Córners Esperados (λ)", f"{lck:.2f}", f"{local}: {lck_l:.2f} | {visita}: {lck_v:.2f}")
    c3.metric("🟨 Tarjetas Esperadas (λ)", f"{lt:.2f}", f"Árbitro: {tarj_arb}")

    md = {
        f"Gana {local} (1)": p1, f"Doble Oportunidad 1X ({local})": p1+px, f"Doble Oportunidad X2 ({visita})": p2+px,
        "Over 1.5 Goles": po15, "Over 2.5 Goles": po25, "Ambos Anotan (BTTS Sí)": pbtts,
        "Over 8.5 Córners": pcko85, "Under 10.5 Córners": pcku105, "Over 3.5 Tarjetas": pto35, "Under 5.5 Tarjetas": ptu55
    }
    res = pd.DataFrame({"Mercado": list(md.keys()), "Prob": list(md.values())})
    res["% Modelo"] = (res["Prob"]*100).map("{:.2f}%".format)
    res["Semáforo"] = res["Prob"].apply(lambda x: "🟢 ALTA" if x>=0.72 else ("🟡 MEDIA" if x>=0.62 else "⚪ BAJA"))
    st.dataframe(res[["Mercado", "% Modelo", "Semáforo"]], use_container_width=True, hide_index=True)

    st.subheader("🎯 Matriz de Marcadores Exactos (0–4 Goles)")
    sub_m = m[:5, :5] * 100
    df_mat = pd.DataFrame(sub_m, index=[f"{local} {i}" for i in range(5)], columns=[f"{visita} {j}" for j in range(5)])
    pares = []
    for i in range(5):
        for j in range(5):
            pares.append((f"{i}-{j}", sub_m[i, j]))
    top3 = sorted(pares, key=lambda x: x[1], reverse=True)[:3]
    t1, t2, t3 = st.columns(3)
    t1.metric("🥇 Marcador #1 Más Probable", top3[0][0], f"{top3[0][1]:.1f}%")
    t2.metric("🥈 Marcador #2", top3[1][0], f"{top3[1][1]:.1f}%")
    t3.metric("🥉 Marcador #3", top3[2][0], f"{top3[2][1]:.1f}%")
    st.dataframe(df_mat.map(lambda v: f"{v:.1f}%"), use_container_width=True)

    st.divider()
    st.subheader("🎯 Selección Manual para la Mesa de Parleys")
    c_sel1, c_sel2, c_sel3 = st.columns([3, 2, 1])
    with c_sel1:
        opciones_pick = [f"{k} ({v*100:.1f}%)" for k, v in md.items()]
        pick_elegido_txt = st.selectbox("Elige el mercado exacto a jugar:", opciones_pick)
        idx_pick = opciones_pick.index(pick_elegido_txt)
        pick_nombre = list(md.keys())[idx_pick]
        pick_prob = list(md.values())[idx_pick]
    with c_sel2:
        st.write("")
        st.write("")
        if st.button(f"➕ Agregar Pick a la Mesa", type="primary"):
            st.session_state.jornada.append({
                "Fecha": pd.Timestamp.now().strftime("%Y-%m-%d"),
                "Partido": f"{local} vs {visita}",
                "Pick": pick_nombre,
                "Prob": pick_prob,
                "Estado": "⏳ Pendiente"
            })
            st.success(f"Agregado: {local} vs {visita} -> {pick_nombre}")
    with c_sel3:
        st.write("")
        st.write("")
        if st.button("🗑️ Limpiar Mesa"):
            st.session_state.jornada = []
            st.rerun()

    if st.session_state.jornada:
        st.subheader(f"🎟️ Mesa de Parleys ({len(st.session_state.jornada)} selecciones)")
        for idx_j, item_j in enumerate(st.session_state.jornada):
            col_m1, col_m2, col_m3, col_m4 = st.columns([3, 3, 1.5, 1])
            col_m1.write(f"**{item_j['Partido']}**")
            col_m2.write(f"`{item_j['Pick']}`")
            col_m3.write(f"**{item_j['Prob']*100:.1f}%**")
            if col_m4.button("❌", key=f"del_{idx_j}"):
                st.session_state.jornada.pop(idx_j)
                st.rerun()
        dfj = pd.DataFrame(st.session_state.jornada)
        k1, k2 = st.columns(2)
        with k1:
            st.markdown("### 🛡️ Boleto #1: Base Corto (Primeros 4)")
            b_base = dfj.head(4)
            for _, r in b_base.iterrows():
                st.write(f"✅ **{r['Partido']}**: `{r['Pick']}` ({r['Prob']*100:.1f}%)")
            st.info(f"**Probabilidad Real Conjunta:** `{np.prod(b_base['Prob'])*100:.1f}%`")
        with k2:
            st.markdown("### 🚀 Boleto #2: Combinado (Hasta 6)")
            b_rec = dfj.head(6)
            for _, r in b_rec.iterrows():
                st.write(f"⚡ **{r['Partido']}**: `{r['Pick']}` ({r['Prob']*100:.1f}%)")
            st.warning(f"**Probabilidad Real Conjunta:** `{np.prod(b_rec['Prob'])*100:.1f}%`")

        if k1.button("💾 Guardar esta Mesa en mi Bitácora Histórica"):
            df_g = dfj.copy()
            df_g["Fecha"] = datetime.now().strftime("%Y-%m-%d %H:%M"); df_g["Liga"] = liga_sel if modo == "🌐 Descarga Automática Web (En Vivo)" else "Excel Maestro"
            df_g["Boleto"] = f"Boleto #{len(dfj)} selecciones"
            df_g["Estado"] = "⏳ Pendiente"
            df_g["Prob"] = (df_g["Prob"] * 100).round(1).astype(str) + "%"
            df_g = df_g[["Fecha", "Liga", "Partido", "Pick", "Prob", "Boleto", "Estado"]]
            agregar_filas_nube(df_g)
            st.success("✅ Guardado y sincronizado en Google Sheets (visible al instante en PC, iPad y Celular).")

st.divider()
st.subheader("📈 Bitácora Histórica y Efectividad Real (Sincronizada en Google Sheets)")
b_sync1, b_sync2 = st.columns(2)
if b_sync1.button("🔄 Sincronizar ahora con Google Sheets"):
    st.rerun()
if b_sync2.button("🧹 Eliminar Picks Repetidos"):
    hist_dup = leer_bitacora_nube()
    if not hist_dup.empty and "Partido" in hist_dup.columns and "Pick" in hist_dup.columns:
        antes = len(hist_dup)
        hist_limpio = hist_dup.drop_duplicates(subset=["Partido", "Pick"], keep="first").reset_index(drop=True)
        despues = len(hist_limpio)
        guardar_bitacora_nube(hist_limpio)
        st.success(f"✅ Se eliminaron {antes - despues} picks repetidos en Google Sheets.")
        st.rerun()
hist = leer_bitacora_nube()
if not hist.empty:
    col_res = "Estado" if "Estado" in hist.columns else "Resultado"
    tot = len(hist)
    gan = len(hist[hist[col_res].astype(str).str.contains("Ganado", na=False)])
    per = len(hist[hist[col_res].astype(str).str.contains("Perdido", na=False)])
    resueltos = gan + per
    win_rate = (gan / resueltos * 100) if resueltos > 0 else 0.0

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Total Picks Guardados", tot)
    m2.metric("Ganados ✅", gan)
    m3.metric("Perdidos ❌", per)
    m4.metric("Efectividad Real", f"{win_rate:.1f}%")

    hist_vista = hist.copy()
    hist_vista["🗑️ Eliminar"] = False
    edited_df = st.data_editor(
        hist_vista,
        column_config={
            col_res: st.column_config.SelectboxColumn(col_res, options=["⏳ Pendiente", "✅ Ganado", "❌ Perdido"], required=True),
            "🗑️ Eliminar": st.column_config.CheckboxColumn("🗑️ Eliminar", default=False)
        },
        use_container_width=True,
        num_rows="dynamic"
    )
    if st.button("💾 Actualizar Resultados"):
        df_guardar = edited_df[edited_df["🗑️ Eliminar"] == False].drop(columns=["🗑️ Eliminar"]).reset_index(drop=True)
        guardar_bitacora_nube(df_guardar)
        st.success("✅ Bitácora actualizada y sincronizada en Google Sheets (PC, iPad y Celular).")
        st.rerun()
else:
    st.info("Aún no tienes picks en tu Google Sheet. Guarda una combinación desde la Mesa de Parleys.")
