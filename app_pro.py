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
    for item in entries:
        eq = item["team"]["displayName"]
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
        filas_local.append([eq, gf_l, ga_l, 4.5, 4.0, round(3.8+gf_l*1.4,2), round(3.6+ga_l*1.1,2), 12.0, 11.0, gf_l, ga_l, 2.0, 2.1, 11.0, 11.0, jer, rac])
        filas_visita.append([eq, gf_v, ga_v, 4.0, 4.5, round(3.3+gf_v*1.3,2), round(4.0+ga_v*1.1,2), 11.0, 12.0, gf_v, ga_v, 2.3, 2.0, 11.0, 11.0, jer, rac])
    cols = ["Equipo","GF_J","GC_J","TirosP_F","TirosP_C","CK_F","CK_C","Rem_F","Rem_C","xG_F","xG_C","Tarj_Prop","Tarj_Riv","Fls_Com","Fls_Rec","JERARQUIA","RACHA_GOL"]
    return pd.DataFrame(filas_local, columns=cols), pd.DataFrame(filas_visita, columns=cols), pj_max

st.sidebar.header("📡 Fuente de Datos")
modo = st.sidebar.radio("Selecciona cómo cargar estadísticas:", ["🌐 Descarga Automática Web (En Vivo)", "📂 Subir Archivo Excel (.xlsx / .xlsm)"])
bd_local, bd_visita, planteles = None, None, None

if modo == "🌐 Descarga Automática Web (En Vivo)":
    liga_sel = st.sidebar.selectbox("Elige la Liga", list(LIGAS_WEB.keys()))
    if st.sidebar.button("Actualizar Datos", type="primary"): pass

    try:
        bd_local, bd_visita, jj = descargar_y_procesar_liga(LIGAS_WEB[liga_sel])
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

if bd_local is not None and bd_visita is not None:
    equipos = bd_local.iloc[:, 0].tolist()
    st.sidebar.header("⚙️ Parámetros del Partido")
    local = st.sidebar.selectbox("Equipo Local", equipos, index=0)
    visita = st.sidebar.selectbox("Equipo Visitante", equipos, index=min(1, len(equipos)-1))
    tarj_arb = st.sidebar.number_input("Prom. Tarjetas Árbitro", value=4.20, step=0.10)
    tarj_lig = st.sidebar.number_input("Prom. Tarjetas Liga", value=4.00, step=0.10)
    tipo = st.sidebar.selectbox("Tipo de Partido", ["Normal", "Derbi / Clásico", "Eliminación / Vuelta"])

    fl, fv = 1.0, 1.0
    if planteles is not None:
        ce, cj, cr = planteles.columns[0], planteles.columns[1], planteles.columns[3]
        st.subheader("👕 Evaluador de XI Titular")
        c1, c2 = st.columns(2)
        with c1:
            jl = planteles[planteles[ce] == local]
            if not jl.empty:
                sl = st.multiselect(f"Titulares {local}", jl[cj].tolist(), default=jl[cj].tolist()[:11])
                if sl: fl = jl[jl[cj].isin(sl)][cr].mean() / jl[cr].nlargest(11).mean()
        with c2:
            jv = planteles[planteles[ce] == visita]
            if not jv.empty:
                sv = st.multiselect(f"Titulares {visita}", jv[cj].tolist(), default=jv[cj].tolist()[:11])
                if sv: fv = jv[jv[cj].isin(sv)][cr].mean() / jv[cr].nlargest(11).mean()

    rl, rv = bd_local[bd_local.iloc[:,0]==local].iloc[0], bd_visita[bd_visita.iloc[:,0]==visita].iloc[0]
    pgf_l, pga_l = bd_local.iloc[:,1].mean(), bd_local.iloc[:,2].mean()
    pgf_v, pga_v = bd_visita.iloc[:,1].mean(), bd_visita.iloc[:,2].mean()
    lg_l = (rl.iloc[1]/pgf_l)*(rv.iloc[2]/pga_v)*pgf_l*((fl/fv)**2)
    lg_v = (rv.iloc[1]/pgf_v)*(rl.iloc[2]/pga_l)*pgf_v*((fv/fl)**2)
    if bd_local.shape[1] >= 17:
        if rl.iloc[15]==-1 or rl.iloc[16]==0: lg_l *= 0.80
        if rv.iloc[15]==-1 or rv.iloc[16]==0: lg_v *= 0.80
    if tipo == "Eliminación / Vuelta": lg_l *= 1.12; lg_v *= 1.12

    pck_l, pckc_l = bd_local.iloc[:,5].mean(), bd_local.iloc[:,6].mean()
    pck_v, pckc_v = bd_visita.iloc[:,5].mean(), bd_visita.iloc[:,6].mean()
    lck_l = (rl.iloc[5]/pck_l)*(rv.iloc[6]/pckc_v)*pck_l
    lck_v = (rv.iloc[5]/pck_v)*(rl.iloc[6]/pckc_l)*pck_v
    if tipo == "Derbi / Clásico": lck_l *= 1.38; lck_v *= 1.38
    elif tipo == "Eliminación / Vuelta": lck_l *= 1.22; lck_v *= 1.22

    lt = (rl.iloc[11] + rv.iloc[11]) * (tarj_arb / tarj_lig)
    if tipo == "Derbi / Clásico": lt *= 1.18
    elif tipo == "Eliminación / Vuelta": lt *= 1.12

    g = np.arange(0, 9)
    m = np.outer(poisson.pmf(g, lg_l), poisson.pmf(g, lg_v))
    p1, px, p2 = np.tril(m,-1).sum(), np.trace(m), np.triu(m,1).sum()
    po15 = 1 - (m[0,0]+m[1,0]+m[0,1])
    po25 = 1 - (m[0,0]+m[1,0]+m[0,1]+m[2,0]+m[1,1]+m[0,2])
    pbtts = 1 - (m[0,:].sum()+m[:,0].sum()-m[0,0])
    lck = lck_l + lck_v
    pcko85 = 1 - poisson.cdf(8, lck)
    pcku105 = 0.0 if tipo=="Derbi / Clásico" else poisson.cdf(10, lck)
    pto35 = 1 - poisson.cdf(3, lt)
    ptu55 = 0.0 if tipo=="Derbi / Clásico" else poisson.cdf(5, lt)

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
        dfj = pd.DataFrame(st.session_state.jornada)
        df_vista = dfj.copy()
        df_vista["% Modelo"] = (df_vista["Prob"] * 100).map("{:.1f}%".format)
        st.dataframe(df_vista[["Partido", "Pick", "% Modelo"]], use_container_width=True, hide_index=True)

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

        if st.button("💾 Guardar esta Mesa en mi Bitácora Histórica"):
            ruta_hist = r"C:\futbol_env\historial_picks.csv"
            try:
                hist_prev = pd.read_csv(ruta_hist)
                hist_nuevo = pd.concat([hist_prev, dfj], ignore_index=True)
            except FileNotFoundError:
                hist_nuevo = dfj
            hist_nuevo.to_csv(ruta_hist, index=False, encoding="utf-8-sig")
            st.success("✅ Guardado en C:\\futbol_env\\historial_picks.csv")

st.divider()
st.subheader("📈 Bitácora Histórica y Efectividad Real")
ruta_hist = r"C:\futbol_env\historial_picks.csv"
try:
    df_hist = pd.read_csv(ruta_hist)
    if not df_hist.empty:
        df_editado = st.data_editor(
            df_hist,
            column_config={
                "Estado": st.column_config.SelectboxColumn(
                    "Resultado",
                    options=["⏳ Pendiente", "✅ Ganado", "❌ Perdido"],
                    required=True,
                ),
                "Prob": st.column_config.NumberColumn("Probabilidad", format="%.2f"),
            },
            use_container_width=True,
            hide_index=True,
        )
        col_g1, col_g2 = st.columns([1, 3])
        with col_g1:
            if st.button("💾 Actualizar Resultados"):
                df_editado.to_csv(ruta_hist, index=False, encoding="utf-8-sig")
                st.success("Bitácora actualizada")
        resueltos = df_editado[df_editado["Estado"].isin(["✅ Ganado", "❌ Perdido"])]
        if len(resueltos) > 0:
            ganados = (resueltos["Estado"] == "✅ Ganado").sum()
            efectividad = (ganados / len(resueltos)) * 100
            col_g2.metric("🏆 Efectividad Real Histórica", f"{efectividad:.1f}%", f"{ganados} ganados de {len(resueltos)} resueltos")
except FileNotFoundError:
    st.caption("Aún no tienes picks guardados en tu bitácora. Agrega partidos a tu mesa y presiona 'Guardar en Bitácora'.")


