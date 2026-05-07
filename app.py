"""
Análisis de Inventario Hotel · Abril 2026
Streamlit app con 6 módulos de análisis.
"""
import io
import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go

st.set_page_config(
    page_title="Inventario Hotel · Abril 2026",
    page_icon="🏨",
    layout="wide",
)

# ── MAPEOS ────────────────────────────────────────────────────────────────────

DEPT_NAMES = {
    "D200": "Desayunos",
    "D201": "RTE Terraza",
    "D202": "(sin asignar)",
    "D203": "Os-Kuro",
    "D204": "(sin asignar)",
    "D205": "BAR Terraza",
    "D206": "Room Service",
    "D990": "Saco (Almacén Gral)",
    "D100": "General / Admin",
    "D101": "General / Admin 2",
}

STOCK_TO_DEPT = {
    "S000": "D990", "S102": "D102", "S110": "D100", "S111": "D990",
    "S112": "D400", "S113": "D100", "S114": "D100", "S115": "D101",
    "S200": "D200", "S201": "D201", "S202": "D202", "S203": "D203",
    "S204": "D204", "S205": "D205", "S206": "D206", "S207": "D990",
    "S290": "D201", "S291": "D990", "S292": "D990", "S300": "D300",
    "S410": "D400", "S420": "D400", "S500": "D500", "S921": "D100",
    "S930": "D990", "S931": "D400", "S932": "D300", "S940": "D990",
    "S999": "D990",
}

TIPO_COLORS = {
    "Venta":                "#EF4444",
    "Transferencia":        "#F59E0B",
    "Compra":               "#10B981",
    "Ajuste negativo":      "#6366F1",
    "Ajuste positivo":      "#8B5CF6",
    "Consumo ensamblado":   "#EC4899",
    "Salida de ensamblado": "#F97316",
}

INTER_SOCIETY = "DERBY HOTELS COLLECTION, S.L."

# ── HELPERS ───────────────────────────────────────────────────────────────────

def dept_label(code: str) -> str:
    name = DEPT_NAMES.get(str(code), str(code))
    return f"{code} – {name}"


def classify_doc(doc: str) -> str:
    doc = str(doc).strip()
    if doc == "CIERRE2026-4":
        return "CIERRE"
    if doc.startswith("LC"):
        return "LC"
    if doc.startswith("LD"):
        return "LD"
    if doc.startswith("TP"):
        return "TP"
    if doc.startswith("CI"):
        return "CI"
    if doc and doc[0].isdigit():
        return "TPV"
    return "OTRO"


def fmt(val: float) -> str:
    try:
        return f"{float(val):,.2f} €"
    except Exception:
        return "—"


# ── CARGA DE DATOS ────────────────────────────────────────────────────────────

@st.cache_data(show_spinner="Cargando Excel…")
def load_data(source) -> pd.DataFrame:
    if isinstance(source, bytes):
        raw = pd.read_excel(io.BytesIO(source))
    else:
        raw = pd.read_excel(source)

    df = raw.copy()

    # ── fecha registro
    fecha_col = "Fecha registro"
    if fecha_col in df.columns:
        if pd.api.types.is_numeric_dtype(df[fecha_col]):
            df[fecha_col] = pd.Timestamp("1899-12-30") + pd.to_timedelta(
                df[fecha_col].astype(int), unit="D"
            )
        elif df[fecha_col].dtype == object:
            def _parse(v):
                try:
                    return pd.Timestamp("1899-12-30") + pd.Timedelta(days=int(float(str(v))))
                except Exception:
                    return pd.to_datetime(v, dayfirst=True, errors="coerce")
            df[fecha_col] = df[fecha_col].apply(_parse)
        # si ya es datetime lo deja Pandas tal cual

    # ── columnas numéricas
    num_cols = [
        "Cantidad", "Cantidad pendiente",
        "Importe coste (Esperado)", "Importe coste (Real)",
        "Cantidad facturada",
    ]
    for c in num_cols:
        if c in df.columns:
            if df[c].dtype == object:
                df[c] = pd.to_numeric(
                    df[c].astype(str).str.replace(",", ".", regex=False),
                    errors="coerce",
                ).fillna(0.0)
            else:
                df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0.0)

    # ── strings limpios
    str_cols = [
        "Nº documento", "Tipo movimiento", "Código Stocks",
        "Código Departamento", "Nombre SMR",
        "SMR Descripción del artículo", "Descripción", "Nº producto",
    ]
    for c in str_cols:
        if c in df.columns:
            df[c] = df[c].astype(str).str.strip()

    # ── columnas derivadas
    dept_fallback = (
        df["Código Departamento"] if "Código Departamento" in df.columns
        else pd.Series("", index=df.index)
    )
    df["Dept_Code"] = df["Código Stocks"].map(STOCK_TO_DEPT).fillna(dept_fallback)
    df["Dept_Label"] = df["Dept_Code"].apply(dept_label)
    df["Doc_Type"]   = df["Nº documento"].apply(classify_doc)
    df["Tipo_Mov"]   = df["Tipo movimiento"].str.strip()
    df["Fecha_Dia"]  = df[fecha_col].dt.date if fecha_col in df.columns else None

    smr_desc = (
        df["SMR Descripción del artículo"] if "SMR Descripción del artículo" in df.columns
        else pd.Series("", index=df.index)
    )
    desc = df["Descripción"] if "Descripción" in df.columns else pd.Series("", index=df.index)
    df["Producto"] = smr_desc.where(
        smr_desc.notna() & (smr_desc != "nan"), desc
    )

    return df


# ── CONSTANTE GLOBAL ──────────────────────────────────────────────────────────

IMP = "Importe coste (Real)"


# ── PÁGINA 1 · DASHBOARD GENERAL ──────────────────────────────────────────────

def page_dashboard(df: pd.DataFrame) -> None:
    st.header("📊 Dashboard General – Abril 2026")

    compras  = df[df["Doc_Type"] == "LC"][IMP].sum()
    devoluc  = df[df["Doc_Type"] == "LD"][IMP].sum()
    ventas   = df[df["Tipo_Mov"] == "Venta"][IMP].sum()
    aj_pos   = df[df["Tipo_Mov"] == "Ajuste positivo"][IMP].sum()
    aj_neg   = df[df["Tipo_Mov"] == "Ajuste negativo"][IMP].sum()
    balance  = df[IMP].sum()

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Compras (LC)",       fmt(compras))
    k2.metric("Devoluciones (LD)",  fmt(devoluc))
    k3.metric("Ventas",             fmt(ventas))
    k4.metric("Ajustes netos",      fmt(aj_pos + aj_neg))
    k5.metric("Balance coste real", fmt(balance))

    st.divider()
    c1, c2 = st.columns(2)

    with c1:
        by_tipo = (
            df.groupby("Tipo_Mov")[IMP].sum()
            .reset_index()
            .sort_values(IMP, ascending=False)
        )
        fig = px.bar(
            by_tipo, x="Tipo_Mov", y=IMP,
            title="Importe por tipo de movimiento",
            color="Tipo_Mov", color_discrete_map=TIPO_COLORS,
            labels={"Tipo_Mov": "", IMP: "€"},
        )
        fig.update_layout(showlegend=False, xaxis_tickangle=-30)
        st.plotly_chart(fig, use_container_width=True)

    with c2:
        by_dept = (
            df.groupby("Dept_Label")[IMP].sum()
            .reset_index()
            .sort_values(IMP, ascending=False)
            .head(15)
        )
        fig2 = px.bar(
            by_dept, x=IMP, y="Dept_Label", orientation="h",
            title="Importe por departamento (top 15)",
            color=IMP, color_continuous_scale="Blues",
            labels={"Dept_Label": "", IMP: "€"},
        )
        fig2.update_layout(
            yaxis=dict(autorange="reversed"),
            coloraxis_showscale=False,
        )
        st.plotly_chart(fig2, use_container_width=True)

    temporal = (
        df.dropna(subset=["Fecha_Dia"])
        .groupby(["Fecha_Dia", "Tipo_Mov"])[IMP].sum()
        .reset_index()
        .sort_values("Fecha_Dia")
    )
    fig3 = px.line(
        temporal, x="Fecha_Dia", y=IMP, color="Tipo_Mov",
        title="Evolución diaria del coste real por tipo de movimiento",
        color_discrete_map=TIPO_COLORS,
        labels={"Fecha_Dia": "Fecha", IMP: "€", "Tipo_Mov": "Tipo"},
    )
    st.plotly_chart(fig3, use_container_width=True)


# ── PÁGINA 2 · POR DEPARTAMENTO ───────────────────────────────────────────────

def page_departamento(df: pd.DataFrame) -> None:
    st.header("🏬 Por Departamento")

    depts = sorted(df["Dept_Label"].dropna().unique())
    sel   = st.selectbox("Departamento", depts)
    sub   = df[df["Dept_Label"] == sel]

    if sub.empty:
        st.warning("Sin datos para este departamento.")
        return

    compras = sub[sub["Doc_Type"] == "LC"][IMP].sum()
    devoluc = sub[sub["Doc_Type"] == "LD"][IMP].sum()
    ventas  = sub[sub["Tipo_Mov"] == "Venta"][IMP].sum()
    te      = sub[(sub["Tipo_Mov"] == "Transferencia") & (sub[IMP] > 0)][IMP].sum()
    ts      = sub[(sub["Tipo_Mov"] == "Transferencia") & (sub[IMP] < 0)][IMP].sum()
    ajustes = sub[sub["Tipo_Mov"].isin(["Ajuste positivo", "Ajuste negativo"])][IMP].sum()
    balance = sub[IMP].sum()

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Compras",              fmt(compras))
    c1.metric("Devoluciones",         fmt(devoluc))
    c2.metric("Ventas",               fmt(ventas))
    c3.metric("Trans. entrada",       fmt(te))
    c3.metric("Trans. salida",        fmt(ts))
    c4.metric("Ajustes netos",        fmt(ajustes))
    c4.metric("Balance neto",         fmt(balance))

    st.divider()
    left, right = st.columns([3, 2])

    with left:
        st.subheader("Top 20 productos por importe")
        top = (
            sub.groupby("Producto")[IMP].sum()
            .reset_index()
            .assign(_abs=lambda d: d[IMP].abs())
            .sort_values("_abs", ascending=False)
            .drop(columns="_abs")
            .head(20)
        )
        top[IMP] = top[IMP].apply(fmt)
        st.dataframe(top, use_container_width=True, hide_index=True)

    with right:
        st.subheader("Distribución por tipo")
        dist = sub.groupby("Tipo_Mov")[IMP].sum().reset_index()
        dist = dist[dist[IMP].abs() > 0]
        fig = px.pie(
            dist, names="Tipo_Mov", values=IMP,
            color="Tipo_Mov", color_discrete_map=TIPO_COLORS,
        )
        fig.update_traces(textposition="inside", textinfo="percent+label")
        st.plotly_chart(fig, use_container_width=True)


# ── PÁGINA 3 · COMPRAS ────────────────────────────────────────────────────────

def page_compras(df: pd.DataFrame) -> None:
    st.header("🛒 Compras y Devoluciones")

    base = df[df["Doc_Type"].isin(["LC", "LD"])].copy()

    with st.expander("Filtros", expanded=True):
        cf1, cf2, cf3 = st.columns(3)
        with cf1:
            dept_opts = ["Todos"] + sorted(base["Dept_Label"].dropna().unique())
            dept_sel  = st.selectbox("Departamento", dept_opts, key="c_dept")
        with cf2:
            prov_opts = ["Todos"] + sorted(
                v for v in base["Nombre SMR"].dropna().unique() if v not in ("nan", "")
            )
            prov_sel = st.selectbox("Proveedor (SMR)", prov_opts, key="c_prov")
        with cf3:
            min_f = base["Fecha registro"].dropna().min()
            max_f = base["Fecha registro"].dropna().max()
            rango = st.date_input(
                "Rango de fechas",
                value=(min_f.date(), max_f.date()) if pd.notna(min_f) else None,
                key="c_fecha",
            )

    filt = base.copy()
    if dept_sel != "Todos":
        filt = filt[filt["Dept_Label"] == dept_sel]
    if prov_sel != "Todos":
        filt = filt[filt["Nombre SMR"] == prov_sel]
    if isinstance(rango, (list, tuple)) and len(rango) == 2:
        filt = filt[filt["Fecha registro"].dt.date.between(rango[0], rango[1])]

    c1, c2 = st.columns(2)
    with c1:
        top_prov = (
            filt[filt["Nombre SMR"].notna() & (filt["Nombre SMR"] != "nan")]
            .groupby("Nombre SMR")[IMP].sum()
            .reset_index()
            .sort_values(IMP, ascending=False)
            .head(15)
        )
        fig = px.bar(
            top_prov, x=IMP, y="Nombre SMR", orientation="h",
            title="Top 15 proveedores",
            color=IMP, color_continuous_scale="Greens",
            labels={"Nombre SMR": "", IMP: "€"},
        )
        fig.update_layout(yaxis=dict(autorange="reversed"), coloraxis_showscale=False)
        st.plotly_chart(fig, use_container_width=True)

    with c2:
        top_prod = (
            filt.groupby("Producto")[IMP].sum()
            .reset_index()
            .sort_values(IMP, ascending=False)
            .head(15)
        )
        fig2 = px.bar(
            top_prod, x=IMP, y="Producto", orientation="h",
            title="Top 15 productos comprados",
            color=IMP, color_continuous_scale="Greens",
            labels={"Producto": "", IMP: "€"},
        )
        fig2.update_layout(yaxis=dict(autorange="reversed"), coloraxis_showscale=False)
        st.plotly_chart(fig2, use_container_width=True)

    st.subheader("Resumen por proveedor y tipo de documento")
    resumen = (
        filt.groupby(["Nombre SMR", "Doc_Type"])[IMP].sum()
        .unstack(fill_value=0)
        .reset_index()
    )
    st.dataframe(resumen, use_container_width=True, hide_index=True)

    st.subheader("Detalle completo")
    cols_show = ["Fecha registro", "Doc_Type", "Nº documento", "Nombre SMR",
                 "Producto", "Cantidad", IMP, "Dept_Label"]
    show = filt[[c for c in cols_show if c in filt.columns]].copy()
    show[IMP] = show[IMP].apply(fmt)
    st.dataframe(show.sort_values("Fecha registro"), use_container_width=True, hide_index=True)

    csv = filt.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig")
    st.download_button("⬇ Exportar CSV", csv, "compras_abril2026.csv", "text/csv")


# ── PÁGINA 4 · VENTAS Y TRASPASOS ─────────────────────────────────────────────

def page_ventas(df: pd.DataFrame) -> None:
    st.header("💳 Ventas y Traspasos")

    ventas_tpv  = df[(df["Doc_Type"] == "TPV") & (df["Tipo_Mov"] == "Venta")]
    ventas_isoc = df[(df["Nombre SMR"] == INTER_SOCIETY) & (df["Tipo_Mov"] == "Venta")]
    traspasos   = df[df["Tipo_Mov"] == "Transferencia"]

    tab1, tab2, tab3 = st.tabs(["🧾 Ventas TPV", "🏢 Inter-sociedad", "🔄 Traspasos TP"])

    with tab1:
        ticket_totals = ventas_tpv.groupby("Nº documento")[IMP].sum()
        c1, c2, c3 = st.columns(3)
        c1.metric("Total ventas TPV",  fmt(ventas_tpv[IMP].sum()))
        c2.metric("Nº de tickets",     f"{ticket_totals.shape[0]:,}")
        c3.metric("Ticket medio",      fmt(ticket_totals.mean()) if not ticket_totals.empty else "—")

        top_t = (
            ticket_totals.sort_values(ascending=False)
            .head(20)
            .reset_index()
        )
        top_t.columns = ["Nº Ticket", "Importe (€)"]
        top_t["Importe (€)"] = top_t["Importe (€)"].apply(fmt)

        left, right = st.columns([2, 3])
        with left:
            st.subheader("Top 20 tickets")
            st.dataframe(top_t, use_container_width=True, hide_index=True)
        with right:
            by_dept_tpv = ventas_tpv.groupby("Dept_Label")[IMP].sum().reset_index()
            fig = px.pie(
                by_dept_tpv, names="Dept_Label", values=IMP,
                title="Ventas TPV por departamento",
            )
            fig.update_traces(textposition="inside", textinfo="percent+label")
            st.plotly_chart(fig, use_container_width=True)

    with tab2:
        c1, c2 = st.columns(2)
        c1.metric("Total inter-sociedad", fmt(ventas_isoc[IMP].sum()))
        c2.metric("Nº documentos",        f"{ventas_isoc['Nº documento'].nunique():,}")

        top_p = (
            ventas_isoc.groupby("Producto")[IMP].sum()
            .reset_index()
            .sort_values(IMP, ascending=False)
            .head(20)
        )
        fig2 = px.bar(
            top_p, x=IMP, y="Producto", orientation="h",
            title=f"Top productos → {INTER_SOCIETY}",
            color=IMP, color_continuous_scale="Reds",
            labels={"Producto": "", IMP: "€"},
        )
        fig2.update_layout(yaxis=dict(autorange="reversed"), coloraxis_showscale=False)
        st.plotly_chart(fig2, use_container_width=True)

    with tab3:
        c1, c2 = st.columns(2)
        c1.metric("Importe total traspasos", fmt(traspasos[IMP].sum()))
        c2.metric("Nº documentos TP",        f"{traspasos['Nº documento'].nunique():,}")

        # Reconstruir flujo origen→destino por documento TP
        tp_doc = (
            traspasos.groupby(["Nº documento", "Dept_Label"])[IMP].sum()
            .reset_index()
        )
        origins = (
            tp_doc[tp_doc[IMP] < 0]
            .rename(columns={"Dept_Label": "Origen", IMP: "Sal"})
        )
        dests = (
            tp_doc[tp_doc[IMP] > 0]
            .rename(columns={"Dept_Label": "Destino", IMP: "Ent"})
        )
        flow = pd.merge(origins, dests, on="Nº documento")
        flow_sum = (
            flow.groupby(["Origen", "Destino"])["Ent"].sum()
            .reset_index()
            .sort_values("Ent", ascending=False)
        )

        if not flow_sum.empty:
            nodes_list = sorted(
                set(flow_sum["Origen"].tolist() + flow_sum["Destino"].tolist())
            )
            ni = {n: i for i, n in enumerate(nodes_list)}
            sankey = go.Figure(go.Sankey(
                arrangement="snap",
                node=dict(
                    pad=15, thickness=20,
                    line=dict(color="black", width=0.5),
                    label=nodes_list,
                ),
                link=dict(
                    source=[ni[o] for o in flow_sum["Origen"]],
                    target=[ni[d] for d in flow_sum["Destino"]],
                    value=flow_sum["Ent"].tolist(),
                    label=[fmt(v) for v in flow_sum["Ent"]],
                ),
            ))
            sankey.update_layout(title="Flujo de traspasos entre departamentos", height=420)
            st.plotly_chart(sankey, use_container_width=True)

        st.subheader("Tabla de flujos")
        tabla_flow = flow_sum.copy()
        tabla_flow["Ent"] = tabla_flow["Ent"].apply(fmt)
        tabla_flow.columns = ["Origen", "Destino", "Importe (€)"]
        st.dataframe(tabla_flow, use_container_width=True, hide_index=True)

        st.subheader("Balance por departamento")
        balance_dept = traspasos.groupby("Dept_Label")[IMP].sum().reset_index()
        balance_dept["Tipo"] = balance_dept[IMP].apply(lambda x: "Entrada" if x > 0 else "Salida")
        fig_b = px.bar(
            balance_dept, x="Dept_Label", y=IMP, color="Tipo",
            color_discrete_map={"Entrada": "#10B981", "Salida": "#EF4444"},
            title="Balance de traspasos por departamento",
            labels={"Dept_Label": "", IMP: "€"},
        )
        fig_b.update_layout(xaxis_tickangle=-30)
        st.plotly_chart(fig_b, use_container_width=True)


# ── PÁGINA 5 · AJUSTES E INVENTARIO ───────────────────────────────────────────

def page_ajustes(df: pd.DataFrame) -> None:
    st.header("🔧 Ajustes e Inventario")

    cierre  = df[df["Doc_Type"] == "CIERRE"]
    ajustes = df[
        (df["Tipo_Mov"].isin(["Ajuste positivo", "Ajuste negativo"])) &
        (df["Doc_Type"] != "CIERRE")
    ]

    tab1, tab2 = st.tabs(["📅 Cierre CIERRE2026-4", "🔄 Ajustes CI y otros"])

    with tab1:
        c1, c2, c3 = st.columns(3)
        c1.metric("Importe regularizado", fmt(cierre[IMP].sum()))
        c2.metric("Productos afectados",  f"{cierre['Producto'].nunique():,}")
        c3.metric("Nº movimientos",       f"{len(cierre):,}")

        top_c = (
            cierre.groupby("Producto")[IMP].sum()
            .reset_index()
            .assign(_abs=lambda d: d[IMP].abs())
            .sort_values("_abs", ascending=False)
            .drop(columns="_abs")
            .head(20)
        )
        fig = px.bar(
            top_c, x=IMP, y="Producto", orientation="h",
            title="Top 20 productos regularizados en cierre",
            color=IMP, color_continuous_scale="RdYlGn",
            labels={"Producto": "", IMP: "€"},
        )
        fig.update_layout(yaxis=dict(autorange="reversed"))
        st.plotly_chart(fig, use_container_width=True)

        by_dept = (
            cierre.groupby("Dept_Label")[IMP].sum()
            .reset_index()
            .sort_values(IMP, ascending=False)
        )
        by_dept.columns = ["Departamento", "Importe regularizado (€)"]
        by_dept["Importe regularizado (€)"] = by_dept["Importe regularizado (€)"].apply(fmt)
        st.dataframe(by_dept, use_container_width=True, hide_index=True)

    with tab2:
        c1, c2 = st.columns(2)
        c1.metric("Ajustes positivos", fmt(
            ajustes[ajustes["Tipo_Mov"] == "Ajuste positivo"][IMP].sum()
        ))
        c2.metric("Ajustes negativos", fmt(
            ajustes[ajustes["Tipo_Mov"] == "Ajuste negativo"][IMP].sum()
        ))

        ag = ajustes.groupby(["Dept_Label", "Tipo_Mov"])[IMP].sum().reset_index()
        fig = px.bar(
            ag, x="Dept_Label", y=IMP, color="Tipo_Mov", barmode="group",
            title="Ajustes positivos vs negativos por departamento",
            color_discrete_map=TIPO_COLORS,
            labels={"Dept_Label": "", IMP: "€", "Tipo_Mov": "Tipo"},
        )
        fig.update_layout(xaxis_tickangle=-30)
        st.plotly_chart(fig, use_container_width=True)

        pivot = (
            ajustes.groupby(["Dept_Label", "Tipo_Mov"])[IMP].sum()
            .unstack(fill_value=0)
            .reset_index()
        )
        st.dataframe(pivot, use_container_width=True, hide_index=True)

        st.subheader("Detalle de ajustes")
        det_cols = ["Fecha registro", "Doc_Type", "Nº documento", "Tipo_Mov",
                    "Producto", "Cantidad", IMP, "Dept_Label"]
        det = ajustes[[c for c in det_cols if c in ajustes.columns]].copy()
        det[IMP] = det[IMP].apply(fmt)
        st.dataframe(det.sort_values("Fecha registro"), use_container_width=True, hide_index=True)


# ── PÁGINA 6 · BUSCADOR DE PRODUCTO ───────────────────────────────────────────

def page_buscador(df: pd.DataFrame) -> None:
    st.header("🔍 Buscador de Producto")

    q = st.text_input(
        "Buscar por nombre o código de artículo",
        placeholder="Ej: AGUA, cerveza, 010001…",
    )
    if not q:
        st.info("Introduce un término para buscar.")
        return

    mask = (
        df["Producto"].str.contains(q, case=False, na=False) |
        df["Nº producto"].str.contains(q, case=False, na=False)
    )
    res = df[mask].copy()

    if res.empty:
        st.warning(f"Sin resultados para «{q}».")
        return

    st.success(f"{len(res):,} movimientos encontrados.")

    entradas = res[res[IMP] > 0][IMP].sum()
    salidas  = res[res[IMP] < 0][IMP].sum()
    u_ent    = res[res["Cantidad"] > 0]["Cantidad"].sum()
    u_sal    = res[res["Cantidad"] < 0]["Cantidad"].sum()

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Coste entradas", fmt(entradas))
    c2.metric("Coste salidas",  fmt(salidas))
    c3.metric("Coste neto",     fmt(entradas + salidas))
    c4.metric("Ud. entrada",    f"{u_ent:,.0f}")
    c5.metric("Ud. salida",     f"{u_sal:,.0f}")

    prods = sorted(res["Producto"].dropna().unique())
    if len(prods) > 1:
        default = prods[:min(5, len(prods))]
        sel = st.multiselect("Filtrar producto exacto", prods, default=default)
        if sel:
            res = res[res["Producto"].isin(sel)]

    det_cols = ["Fecha registro", "Tipo_Mov", "Doc_Type", "Nº documento",
                "Producto", "Cantidad", IMP, "Dept_Label"]
    det = res[[c for c in det_cols if c in res.columns]].copy()
    det[IMP] = det[IMP].apply(fmt)
    st.dataframe(det.sort_values("Fecha registro"), use_container_width=True, hide_index=True)

    csv = res.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig")
    st.download_button("⬇ Exportar CSV", csv, f"producto_{q[:20]}.csv", "text/csv")


# ── MAIN ──────────────────────────────────────────────────────────────────────

PAGES = {
    "📊 Dashboard General":     page_dashboard,
    "🏬 Por Departamento":      page_departamento,
    "🛒 Compras":               page_compras,
    "💳 Ventas y Traspasos":    page_ventas,
    "🔧 Ajustes e Inventario":  page_ajustes,
    "🔍 Buscador de Producto":  page_buscador,
}

DEFAULT_PATH = r"C:\Users\stray\Desktop\Movs. productos.xlsx"


def main() -> None:
    st.sidebar.title("🏨 Inventario Hotel")
    st.sidebar.caption("Abril 2026")

    with st.sidebar.expander("⚙️ Fuente de datos", expanded=True):
        modo = st.radio("Modo", ["Ruta de archivo", "Subir archivo"], horizontal=True)
        source = None
        if modo == "Ruta de archivo":
            ruta = st.text_input("Ruta del Excel", value=DEFAULT_PATH)
            if ruta:
                source = ruta
        else:
            uploaded = st.file_uploader("Sube el Excel", type=["xlsx", "xls"])
            if uploaded:
                source = uploaded.read()

    if source is None:
        st.info("Configura la fuente de datos en el panel lateral para comenzar.")
        return

    try:
        df = load_data(source)
    except FileNotFoundError:
        st.error("No se encontró el archivo. Comprueba la ruta.")
        return
    except Exception as e:
        st.error(f"Error al cargar el archivo: {e}")
        return

    fecha_col = "Fecha registro"
    if fecha_col in df.columns:
        f_min = df[fecha_col].dropna().min()
        f_max = df[fecha_col].dropna().max()
        st.sidebar.markdown(f"**{len(df):,} filas cargadas**")
        if pd.notna(f_min) and pd.notna(f_max):
            st.sidebar.markdown(
                f"Período: {f_min.strftime('%d/%m/%Y')} – {f_max.strftime('%d/%m/%Y')}"
            )

    st.sidebar.divider()
    page = st.sidebar.radio("Navegación", list(PAGES.keys()))
    PAGES[page](df)


if __name__ == "__main__":
    main()
