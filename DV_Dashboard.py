from io import BytesIO
from pathlib import Path
from typing import NamedTuple
from zipfile import BadZipFile

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st

FILE = "Dataset.xlsx"
SHEET = "RAIAVL_VENTAS"
START, END = pd.Timestamp("2015-01-01"), pd.Timestamp("2025-12-01")
MONTHS = "Enero Febrero Marzo Abril Mayo Junio Julio Agosto Septiembre Octubre Noviembre Diciembre".split()
SOURCE = "https://www.inegi.org.mx/datosprimarios/iavl/"
REPORT = "https://www.inegi.org.mx/contenidos/saladeprensa/boletines/2025/rm_raiavl/rm_raiavl2025_12.pdf"
BANK = ("https://www.banxico.org.mx/publicaciones-y-prensa/reportes-sobre-las-economias-regionales/"
        "recuadros/%7BFB96E3DC-C3AA-C2EE-4A58-646465D31FBD%7D.pdf")
DOF = "https://dof.gob.mx/nota_detalle.php?codigo=5777376&fecha=29/12/2025"
TEAL, NAVY, AMBER, BLUE = "#087F75", "#172F44", "#B45321", "#4069AA"
PALETTE = [TEAL, BLUE, AMBER, "#7755A5", "#49794F", "#A13D70", "#526F88"]
FONT = '"Segoe UI", "Helvetica Neue", Arial, sans-serif'
PAGE_STYLE = """
<style>
[data-testid="stAppViewContainer"], [data-testid="stSidebar"],
[data-testid="stHeading"] :is(h1, h2, h3), [data-testid="stMetricValue"],
[data-testid="stMarkdownContainer"], [data-testid="stWidgetLabel"], [role="dialog"] {
    font-family: "Segoe UI", "Helvetica Neue", Arial, sans-serif;
}
[data-testid="stHeading"] :is(h1, h2) { letter-spacing: -0.025em; }
</style>
"""
SEGMENTS = {"SUV's": "SUVs", "Pick Ups": "Pickups", "Compactos": "Compacts",
            "Subcompactos": "Subcompacts", "Minivans": "Minivans", "De Lujo": "Luxury",
            "Deportivos": "Sports cars"}
COUNTRIES = {"México": "Mexico", "Canadá": "Canada", "Japón": "Japan", "Estados Unidos": "United States",
             "Brasil": "Brazil", "Alemania": "Germany", "Hungría": "Hungary", "Corea del Sur": "South Korea",
             "España": "Spain", "Bélgica": "Belgium", "Italia": "Italy", "Suecia": "Sweden",
             "Tailandia": "Thailand", "Reino Unido": "United Kingdom", "Países Bajos": "Netherlands",
             "Francia": "France", "Turquía": "Türkiye", "Eslovaquia": "Slovakia", "Polonia": "Poland",
             "Taiwán": "Taiwan", "República Checa": "Czechia", "No Especificado": "Unspecified",
             "Finlandia": "Finland"}
EVENTS = [
    ("2020-04", "COVID-19 shock", "April 2020 is the low point in the unfiltered 2015–2025 monthly series. "
     "Compare it with April 2021 to see how a low base can magnify the rebound.", BANK),
    ("2021-01", "Chip shortage", "Banco de México documents semiconductor shortages affecting automotive activity "
     "from early 2021. The sales line reflects several forces, including supply constraints.", BANK),
    ("2026-01", "Tariff reform", "The tariff schedule reform took effect on January 1, 2026 and covered several "
     "automotive tariff lines. RAIAVL sales cannot isolate the reform's effect or identify the duty paid on a vehicle.", DOF),
]


@st.cache_data(show_spinner="Reading INEGI sales records…")
def load_sales(content):
    sales = pd.read_excel(BytesIO(content), sheet_name=SHEET, header=5, engine="openpyxl")
    sales.columns = sales.columns.str.strip()
    names = {"Marca": "Brand", "Modelo": "Model", "Segmento": "Segment", "Origen": "Origin",
             "País origen": "Country of origin", "Cantidad": "Units"}
    year = pd.to_numeric(sales["Año"], errors="coerce")
    month = sales["Mes"].astype("string").str.strip().str.casefold().map(
        {name.casefold(): number for number, name in enumerate(MONTHS, 1)}
    )
    valid = year.notna() & month.notna()
    data = sales.loc[valid, list(names)].rename(columns=names).copy()
    data["Date"] = pd.to_datetime({"year": year[valid].astype(int), "month": month[valid].astype(int), "day": 1})
    for name in ["Brand", "Model", "Segment", "Origin", "Country of origin"]:
        data[name] = data[name].astype("string").str.strip().fillna("Unspecified")
    data["Brand"] = data["Brand"].replace({"Mitsubishi": "Mitsubishi Motors", "JETOUR": "Jetour"})
    data["Segment"] = data["Segment"].replace(SEGMENTS)
    data["Origin"] = data["Origin"].replace({"Nacional": "Domestic", "Importado": "Imported"})
    data["Country of origin"] = data["Country of origin"].replace(COUNTRIES)
    # Dashes remain missing. Published zeros and negative returns keep their original meaning.
    data["Units"] = pd.to_numeric(data["Units"], errors="coerce")
    if data.empty or not data["Units"].notna().any():
        raise ValueError("No monthly sales records with numeric units were found.")
    return data


def units(data, group):
    return data.groupby(group, observed=True)["Units"].sum(min_count=1)


def month_label(date):
    return date.strftime("%b %Y")


def span(dates):
    return month_label(dates[0]) if len(dates) == 1 else f"{month_label(dates[0])} – {month_label(dates[-1])}"


def number(value, fmt=",.0f"):
    return "—" if pd.isna(value) else format(value, fmt)


def subset(data, column, values):
    return data.loc[data[column].isin(values)] if values else data


def chart(fig, key, height=365, **kwargs):
    fig.update_layout(
        template="plotly_white", paper_bgcolor="#FFFFFF", plot_bgcolor="#FFFFFF",
        font=dict(color=NAVY, family=FONT), colorway=PALETTE,
        margin=dict(l=15, r=32, t=38, b=16), height=height,
        legend=dict(orientation="h", y=-0.2, title_text=""),
    )
    fig.update_xaxes(automargin=True, gridcolor="#E9EFF4")
    fig.update_yaxes(automargin=True, gridcolor="#E9EFF4")
    return st.plotly_chart(fig, key=key, width="stretch", theme=None,
                           config={"displaylogo": False, "responsive": True}, **kwargs)


def note(message):
    with st.container(border=True):
        st.markdown(message)


class TimelineEvent(NamedTuple):
    date: pd.Timestamp
    label: str
    explanation: str
    source: str | None
    brands: tuple[str, ...] = ()


@st.dialog("Behind the timeline", width="large")
def event_popup(events, selected, monthly, brand_monthly):
    options = [event.label for event in events]
    label = st.selectbox("Choose a marked event", options, index=options.index(selected))
    date, _, explanation, source, brands = next(event for event in events if event.label == label)
    if brands:
        series = brand_monthly.loc[:, list(brands)].sum(axis=1, min_count=1)
        st.caption(f"{' / '.join(brands)} only · workbook-wide brand totals")
    else:
        series = monthly
        st.caption("Total for the active filters")
    prior_date = date - pd.DateOffset(years=1)
    current, prior = series.reindex([date, prior_date])
    left, right = st.columns(2)
    left.metric(month_label(date), "No record" if pd.isna(current) else number(current) + " units", border=True)
    right.metric(month_label(prior_date), "No record" if pd.isna(prior) else number(prior) + " units", border=True)
    st.write(explanation)
    if pd.isna(current) or pd.isna(prior):
        st.caption("No record means the workbook has no numeric sales value for that month.")
    if source:
        st.link_button("Read the source", source)


def timeline(data, workbook, months, brands, first_seen, popup):
    monthly = units(data, "Date")
    visible = monthly.reindex(months)
    fig = go.Figure(go.Scatter(
        x=months, y=visible, mode="lines+markers", name="Filtered total", connectgaps=False,
        line=dict(width=3, color=TEAL), marker=dict(size=4),
        hovertemplate="%{x|%b %Y}<br>%{y:,.0f} units<extra>Filtered total</extra>",
    ))
    if len(brands) > 1:
        for i, brand in enumerate(brands):
            series = units(data.loc[data["Brand"].eq(brand)], "Date").reindex(months)
            fig.add_scatter(x=months, y=series, name=brand, mode="lines+markers", marker_size=3,
                            line_color=PALETTE[(i + 1) % len(PALETTE)], connectgaps=False)
    events = [TimelineEvent(pd.Timestamp(date), label, detail, source)
              for date, label, detail, source in EVENTS]
    for brand in brands or ["KIA", "MG Motor", "Geely"]:
        if brand in first_seen:
            events.append(TimelineEvent(first_seen[brand], f"{brand} first appears",
                                        "First positive sales record for this brand in the workbook. "
                                        "The commercial launch date may differ.", SOURCE, (brand,)))
    affected = tuple(brand for brand in ("Chirey", "Omoda")
                     if brand in first_seen.index and (not brands or brand in brands))
    if affected:
        events.append(TimelineEvent(pd.Timestamp("2025-05"), f"{' / '.join(affected)} reporting break",
                                    "INEGI documents that the company stopped reporting from May 2025.",
                                    REPORT, affected))

    prior = monthly.reindex(months - pd.DateOffset(years=1)).set_axis(months)
    changes = (visible / prior.where(prior.gt(0)) - 1).dropna()
    if not changes.empty and changes.max() > 0:
        peak = changes.idxmax()
        events.append(TimelineEvent(peak, f"Largest YoY jump ({changes.loc[peak]:+.0%})",
                                    "A small year-ago base can make a rebound look unusually large. "
                                    "Compare the two sales totals above.", None))
        fig.add_scatter(x=[peak], y=[visible[peak]], mode="markers", marker=dict(color=AMBER, size=10),
                        showlegend=False, hovertemplate="Largest YoY jump<extra></extra>")

    events = sorted(event for event in events if months[0] <= event.date <= months[-1])
    for index, event in enumerate(events, 1):
        date = event.date
        fig.add_shape(type="line", x0=date, x1=date, y0=0, y1=1, yref="paper",
                      line=dict(color="#78909E", width=1, dash="dot"))
        fig.add_annotation(x=date, y=1.03 - (index % 3) * 0.073, yref="paper", text=str(index),
                           showarrow=False, bgcolor=NAVY, font=dict(color="white"), borderpad=4)
    fig.update_yaxes(title="Monthly units")
    chart(fig, "market")
    if events:
        event_brands = sorted({brand for event in events for brand in event.brands})
        brand_monthly = units(workbook.loc[workbook["Brand"].isin(event_brands)], ["Date", "Brand"]).unstack()
        brand_monthly = brand_monthly.reindex(columns=event_brands)
        st.caption("Open a numbered event to compare its sales figures with the same month a year earlier.")
        for start in range(0, len(events), 3):
            cols = st.columns(3)
            for index, event in enumerate(events[start:start + 3], start):
                if cols[index - start].button(f"{index + 1}. {event.label}", key=f"event_{index}", width="stretch"):
                    popup.append((event_popup, (events, event.label, monthly, brand_monthly)))


def coverage_matrix(data, months, brands):
    if not brands:
        brands = sorted(data.loc[data["Date"].ge(START) & data["Date"].le(months[-1]), "Brand"].unique())
    available = data.loc[data["Units"].notna(), ["Date", "Brand"]].drop_duplicates()
    counts = available.assign(Reported=1).pivot(index="Brand", columns="Date", values="Reported")
    return counts.reindex(index=brands, columns=months).fillna(0).astype(int)


@st.dialog("Registry coverage by month", width="large")
def coverage_popup(matrix):
    if matrix.empty:
        st.caption("No brands are available for this window.")
        return
    view = st.radio("Show", ["Brands with gaps", "All brands"], horizontal=True)
    visible = matrix.loc[matrix.eq(0).any(axis=1)] if view == "Brands with gaps" else matrix
    if visible.empty:
        st.success("Every selected brand has a numeric record in each selected month.")
        return
    fig = go.Figure(go.Heatmap(
        x=visible.columns, y=visible.index, z=visible.values, zmin=0, zmax=1, showscale=False,
        colorscale=[[0, "#E7EBF0"], [0.49, "#E7EBF0"], [0.5, TEAL], [1, TEAL]],
        text=visible.replace({0: "No numeric record", 1: "Reported"}).values,
        hovertemplate="%{y}<br>%{x|%b %Y}<br>%{text}<extra></extra>",
    ))
    fig.update_yaxes(autorange="reversed")
    chart(fig, "coverage", height=min(680, max(275, len(visible) * 21 + 100)))
    st.caption("Teal means reported. Gray means no numeric record in the workbook. Brand-level coverage is measured before segment and country filters.")


def segment_story(data, months, source_months):
    full = [year for year in sorted(set(months.year))
            if len(months[months.year == year]) == 12 and months[months.year == year].isin(source_months).all()]
    annual = len(full) >= 2
    if annual:
        data = data.loc[data["Date"].dt.year.isin(full)].assign(Period=lambda d: d["Date"].dt.year)
        periods = full
    else:
        data = data.assign(Period=data["Date"])
        periods = months
    volume = units(data, ["Period", "Segment"]).unstack().reindex(periods)
    share = volume.div(volume.sum(axis=1, min_count=1).where(lambda s: s.gt(0)), axis=0).dropna(axis=1, how="all")
    if share.empty:
        return

    final = share.iloc[-1].sort_values(ascending=False)
    order = final.index.tolist()
    columns = min(2, len(order))
    rows = (len(order) + columns - 1) // columns
    st.caption("Share of selected sales by segment. Hover over a point for its share and unit count.")
    scale = st.radio("Vertical scale", ["Same scale for every segment", "Fit each segment"],
                     horizontal=True, key="segment_scale") if columns > 1 else "Fit each segment"
    titles = [f"{segment} · {number(final[segment], '.1%')} at end" for segment in order]
    fig = make_subplots(rows=rows, cols=columns, subplot_titles=titles,
                        vertical_spacing=0.08 if rows > 1 else 0.12, horizontal_spacing=0.13)
    lower = min(0.0, share.min().min())
    upper = max(0.01, share.max().max()) * 1.12
    time_format = "%{x:.0f}" if annual else "%{x|%b %Y}"
    for index, segment in enumerate(order):
        row, col = divmod(index, columns)
        fig.add_scatter(
            x=periods, y=share[segment], name=segment, mode="lines+markers",
            line=dict(width=2.6, color=PALETTE[index % len(PALETTE)]),
            marker_size=5, connectgaps=False, customdata=volume[segment], showlegend=False,
            hovertemplate=time_format + "<br>%{y:.1%} of selected sales<br>%{customdata:,.0f} units<extra>%{fullData.name}</extra>",
            row=row + 1, col=col + 1,
        )
        if annual:
            ticks = sorted(set(periods[::max(1, (len(periods) + 3) // 4)] + periods[-1:]))
            fig.update_xaxes(type="linear", tickmode="array", tickvals=ticks, tickformat="d",
                             row=row + 1, col=col + 1)
        else:
            fig.update_xaxes(type="date", nticks=5, tickformat="%b %Y", row=row + 1, col=col + 1)
        fig.update_yaxes(tickformat=".0%", nticks=4, row=row + 1, col=col + 1,
                         range=[lower, upper] if scale == "Same scale for every segment" else None)
    fig.update_annotations(font_size=14, font_color=NAVY)
    if len(order) % columns:
        fig.update_xaxes(visible=False, row=rows, col=columns)
        fig.update_yaxes(visible=False, row=rows, col=columns)
    chart(fig, "segments", height=rows * 135 + 95)

    if final.notna().any() and len(order) > 1:
        leader = final.idxmax()
        first = share.iloc[0][leader]
        last = final[leader]
        if pd.notna(first):
            note(f"**{leader} lead the latest period at {last:.1%}.** "
                 f"Their share moved **{(last - first) * 100:+.1f} pp** across the displayed period.")
    st.caption("Annual view shows full calendar years within the time window." if annual else "Monthly view for this time window.")


def compare(data, dimensions, previous, current):
    def period(months, label):
        sample = data.loc[data["Date"].isin(months)]
        count = sample.dropna(subset=["Units"]).groupby(dimensions)["Date"].nunique()
        return pd.concat([units(sample, dimensions).rename(label), count.rename(label + " months")], axis=1)

    result = pd.concat([period(previous, "Previous units"), period(current, "Latest units")], axis=1).reset_index()
    result["Comparable"] = result["Previous units months"].eq(len(previous)) & result["Latest units months"].eq(len(current))
    result["Unit change"] = (result["Latest units"] - result["Previous units"]).where(result["Comparable"])
    result["Unit growth (%)"] = result["Unit change"].div(result["Previous units"].where(lambda s: s.gt(0))) * 100
    return result


@st.dialog("Market mix and sourcing", width="large")
def origin_popup(mix, segment, comparable_period):
    selected = st.selectbox("Segment", sorted(mix["Segment"].unique()),
                            index=sorted(mix["Segment"].unique()).index(segment))
    rows = mix.loc[mix["Segment"].eq(selected)]
    domestic = rows.loc[rows["Origin"].eq("Domestic"), "Latest units"].sum(min_count=1)
    total = rows["Latest units"].sum(min_count=1)
    share = domestic / total if total > 0 else float("nan")
    left, right = st.columns(2)
    left.metric("Domestic units", number(domestic), border=True)
    right.metric("Domestic share of selected sales", number(share, ".1%"), border=True)
    by_origin = rows.dropna(subset=["Latest units"])
    if not by_origin.empty:
        fig = px.bar(by_origin, x="Latest units", y="Origin", color="Origin", orientation="h",
                     color_discrete_map={"Domestic": TEAL, "Imported": BLUE},
                     text_auto=",.0f")
        fig.update_layout(showlegend=False)
        chart(fig, "origin_detail", height=220)
    st.caption(comparable_period + ". Shares use the active filters. Country of origin describes the vehicles sold.")


def origin_story(data, previous, current, popup):
    mix = compare(data, ["Segment", "Origin"], previous, current)
    comparable = mix.dropna(subset=["Unit change"]).sort_values("Unit change")
    if comparable.empty:
        st.info("The selected segment and origin combinations lack complete observations in the matched periods.")
    else:
        fig = px.bar(comparable, x="Unit change", y="Segment", color="Origin", orientation="h",
                     barmode="relative", color_discrete_map={"Domestic": TEAL, "Imported": BLUE},
                     hover_data={"Previous units": ":,.0f", "Latest units": ":,.0f", "Unit change": ":+,.0f"})
        fig.update_xaxes(title="Change in reported units versus the same months a year earlier", zeroline=True)
        chart(fig, "origin")
        best = comparable.iloc[-1]
        if best["Unit change"] > 0:
            segment = best["Segment"]
            total_change = comparable.loc[comparable["Segment"].eq(segment), "Unit change"].sum()
            groups = mix.loc[mix["Segment"].eq(segment)]
            explanation = ""
            if len(groups) > 1 and groups["Comparable"].all() and total_change > 0 and best["Unit change"] <= total_change:
                explanation = f" That is **{best['Unit change'] / total_change:.0%}** of the segment’s net increase."
            note(f"**{segment} · {best['Origin'].lower()} origin added {best['Unit change']:,.0f} units**, "
                 "the largest increase among the comparable groups." + explanation)
    st.caption("Bars require numeric records in every matched month. The pop-up shows observed volume and mix, including partially reported groups.")
    if not mix.empty and st.button("Explore the origin mix", key="origin_button"):
        popup.append((origin_popup, (mix, comparable.iloc[-1]["Segment"] if not comparable.empty else mix.iloc[0]["Segment"], span(current))))


@st.dialog("From brand to inventory", width="large")
def brand_popup(data, market, months, current, ranking, initial_brand):
    options = ranking["Brand"].tolist()
    brand = st.selectbox("Brand to investigate", options, index=options.index(initial_brand))
    row = ranking.loc[ranking["Brand"].eq(brand)].iloc[0]
    left, mid, right = st.columns(3)
    left.metric("Latest reported units", number(row["Latest units"]), border=True)
    mid.metric("Share of selected market", number(row["Latest share"], ".2f") + "%" if pd.notna(row["Latest share"]) else "—", border=True)
    right.metric("Year-over-year unit growth", number(row["Unit growth (%)"], "+.1f") + "%" if pd.notna(row["Unit growth (%)"]) else "—", border=True)
    if not row["Comparable"]:
        st.warning("One or both periods have missing months for this brand under the active filters.")
    models_tab, trend_tab = st.tabs(["Opening inventory", "Share over time"])
    selected = data.loc[data["Brand"].eq(brand)]
    with models_tab:
        models = units(selected.loc[selected["Date"].isin(current)], ["Model", "Segment"])
        models = models.dropna().nlargest(8).sort_values().reset_index()
        if models.empty:
            st.info("This brand has no model-level units in the latest period under the selected filters.")
        else:
            fig = px.bar(models, x="Units", y="Model", color="Segment", orientation="h", text_auto=",.0f",
                         title="Highest-volume reported models")
            fig.update_yaxes(categoryorder="array", categoryarray=models["Model"].unique().tolist())
            chart(fig, "models", height=340)
        st.caption("Use the model ranking to start conversations about local demand, margins and supply.")
    with trend_tab:
        total = units(market, "Date").reindex(months)
        observed = units(selected, "Date").reindex(months)
        share = observed.div(total.where(total.gt(0)))
        if share.notna().any():
            fig = go.Figure(go.Scatter(x=months, y=share, mode="lines+markers", connectgaps=False,
                                       line_color=TEAL, marker_size=4, name=brand,
                                       hovertemplate="%{x|%b %Y}<br>%{y:.2%} market share"))
            fig.update_yaxes(tickformat=".0%", title="Share of selected market")
            chart(fig, "brand_history", height=310)
        else:
            st.info("This brand has no reported share in the selected window.")
        st.caption("Monthly denominator includes all reporting brands within the selected segments and origins. Gaps remain visible.")


def brand_story(data, market, months, previous, current, popup):
    ranking = compare(data, "Brand", previous, current).sort_values("Latest units", ascending=False)
    if ranking.empty:
        st.info("No brands have records in the comparison periods.")
        return
    for period, name in [(previous, "Previous"), (current, "Latest")]:
        denominator = market.loc[market["Date"].isin(period), "Units"].sum(min_count=1)
        ranking[name + " share"] = ranking[name + " units"] / denominator * 100 if denominator > 0 else float("nan")
    ranking["Share change (pp)"] = (ranking["Latest share"] - ranking["Previous share"]).where(ranking["Comparable"])
    tab_a, tab_b = st.tabs(["Volume ranking", "Growth vs. share"])
    with tab_a:
        leaders = ranking.dropna(subset=["Latest units"]).head(10).sort_values("Latest units")
        if not leaders.empty:
            fig = px.bar(leaders, x="Latest units", y="Brand", color="Comparable", orientation="h",
                         color_discrete_map={True: TEAL, False: "#7890A4"}, hover_data=["Latest share"],
                         text_auto=",.0f")
            fig.for_each_trace(lambda trace: trace.update(name="Matched months" if trace.name == "True" else "Coverage gap"))
            fig.update_yaxes(categoryorder="array", categoryarray=leaders["Brand"].tolist())
            chart(fig, "rank", height=390)
        else:
            st.info("There are no numeric brand records in the latest period.")
    with tab_b:
        points = ranking.dropna(subset=["Unit growth (%)", "Share change (pp)"])
        points = points.loc[points["Latest units"].gt(0)].head(12)
        if points.empty:
            st.info("This selection has no brands with a comparable growth rate and share change.")
        else:
            fig = px.scatter(points, x="Unit growth (%)", y="Share change (pp)", size="Latest units",
                             hover_name="Brand", text="Brand", size_max=36,
                             hover_data={"Latest units": ":,.0f", "Unit growth (%)": ":+.1f", "Share change (pp)": ":+.2f"})
            fig.update_traces(textposition="top center", marker_color=TEAL)
            fig.add_hline(y=0, line_color="#8093A0", line_dash="dash")
            fig.add_vline(x=0, line_color="#8093A0", line_dash="dash")
            chart(fig, "momentum", height=400)
            st.caption("An upper-right point gained both units and market share. Bubble size shows latest-period volume.")
    if (~ranking["Comparable"]).any():
        st.caption("Brands with missing months are excluded from the momentum chart. The volume ranking shows observed units.")
    st.caption("Brand shares use all reporting brands in the selected segments and countries, even when the brand filter is active.")
    col, action = st.columns([2, 1], vertical_alignment="bottom")
    brand = col.selectbox("Inspect a brand’s models", ranking["Brand"].tolist())
    if action.button("Open brand brief", key="brand_button", width="stretch"):
        popup.append((brand_popup, (data, market, months, current, ranking, brand)))


@st.dialog("Sources and limitations", width="large")
def methods_popup():
    st.markdown("**Why retail sales?** The RAIAVL table tracks retail units by brand, model, segment and country of origin. "
                "Those fields help size a dealership assortment. Production and export tables address factory output and foreign demand.")
    st.markdown("**Coverage.** Published zeros and negative returns are preserved. A dash is missing. "
                "Mitsubishi and Mitsubishi Motors are combined. Jetour and Jetour Soueast are separate series.")
    st.markdown("**Before committing capital.** Add local demand, allocation, dealer terms, inventory turn and model-level margin. "
                "This sales file cannot measure non-reporting brands, customs import flows, retail prices, plant-level output or powertrain.")
    st.link_button("INEGI · RAIAVL overview", SOURCE)
    st.link_button("INEGI · Reporting breaks", REPORT)


def main():
    st.set_page_config(page_title="Mexico dealership investment", layout="wide")
    st.markdown(PAGE_STYLE, unsafe_allow_html=True)
    st.title("Which brand should an investor open a dealership with in Mexico?")
    st.write("A market analyst’s briefing for an investor choosing a distribution partner and an opening inventory mix.")
    popup = []
    with st.sidebar:
        st.header("Explore the market")
        upload = st.file_uploader("INEGI sales workbook", type=["xlsx"])
    folder = Path(__file__).resolve().parent
    paths = [folder / FILE, folder / "upload" / FILE]
    path = next((candidate for candidate in paths if candidate.is_file()), None)
    if upload is None and path is None:
        st.info(f"Upload {FILE} in the sidebar or place it beside this script.")
        st.stop()
    try:
        workbook = load_sales(upload.getvalue() if upload is not None else path.read_bytes())
    except (ValueError, KeyError, OSError, BadZipFile, ImportError) as error:
        st.error(f"Could not read {SHEET}. {error}")
        st.stop()

    all_sales = workbook.loc[workbook["Date"].ge(START)]
    source_months = pd.DatetimeIndex(all_sales.loc[all_sales["Units"].notna(), "Date"].unique()).sort_values()
    first_seen = workbook.loc[workbook["Units"].gt(0)].groupby("Brand")["Date"].min()
    with st.sidebar:
        partial = st.checkbox("Include available 2026 months", disabled=2026 not in source_months.year)
        cutoff = pd.Timestamp("2026-12-01") if partial else END
        enabled = source_months[source_months <= cutoff]
        if enabled.empty:
            st.warning("The workbook has no numeric records in the enabled period.")
            st.stop()
        calendar = pd.date_range(enabled[0], enabled[-1], freq="MS")
        start, end = calendar[0], calendar[-1]
        if len(calendar) > 1:
            start, end = st.select_slider("Time window", options=calendar.tolist(), value=(start, end),
                                          format_func=month_label, key=f"window_{partial}")
        choices = all_sales.loc[all_sales["Date"].le(cutoff)]
        filters = {}
        for dimension in ["Brand", "Segment", "Country of origin"]:
            options = sorted(choices[dimension].unique())
            key = "filter_" + dimension
            saved = st.session_state.get(key, [])
            valid = [value for value in saved if value in options]
            if valid != saved:
                st.session_state[key] = valid
            filters[dimension] = st.multiselect(dimension, options, placeholder="All", key=key)

    months = pd.date_range(start, end, freq="MS")
    brands = filters["Brand"]
    market = subset(subset(all_sales, "Segment", filters["Segment"]), "Country of origin", filters["Country of origin"])
    filtered = subset(market, "Brand", brands)
    visible = filtered.loc[filtered["Date"].isin(months)]
    current = months[months.year == end.year]
    previous = current - pd.DateOffset(years=1)
    observed = units(filtered, "Date").dropna()
    latest = observed.reindex(current).sum(min_count=1)
    prior = observed.reindex(previous).sum(min_count=1)
    comparable = current.isin(observed.index).all() and previous.isin(observed.index).all() and prior > 0
    st.caption(f"RAIAVL retail sales · {span(months)}")
    if end.year == 2026:
        st.warning(f"2026 data extend through {month_label(enabled[-1])} in this workbook. Comparisons use the same months in 2025.")
    headline = st.columns(3)
    headline[0].metric("Latest-period units", number(latest), border=True)
    headline[1].metric("Change vs. the same months last year", number(latest / prior - 1, "+.1%") if comparable else "—", border=True)
    headline[2].metric("Months in view", str(len(months)), border=True)
    st.caption(f"Latest period {span(current)} · Prior period {span(previous)}")

    coverage = coverage_matrix(workbook, months, brands)
    gaps = coverage.eq(0).any(axis=1)
    missing_examples = [brand for brand in ["BYD", "Tesla"] if brand not in set(choices["Brand"])]
    cover_note = f" **{int(gaps.sum())} of {len(gaps)} brands** in scope have at least one month without a numeric record."
    if brands and gaps.any():
        cover_note += " Affected: " + ", ".join(gaps.index[gaps][:6]) + (" and others." if gaps.sum() > 6 else ".")
    if missing_examples:
        cover_note += " Absent from this workbook period: " + ", ".join(missing_examples) + "."
    st.warning("**Registry coverage.**" + cover_note)
    if st.button("Open coverage map", key="coverage_button"):
        popup.append((coverage_popup, (coverage,)))

    st.markdown("---")
    st.header("How much room is there to grow?")
    if visible["Units"].notna().any():
        timeline(filtered, workbook, months, brands, first_seen, popup)
    else:
        st.info("No numeric sales records match this combination in the selected window.")

    st.markdown("---")
    st.header("What are buyers choosing now?")
    if visible["Units"].notna().any():
        segment_story(visible, months, source_months)
    if current.isin(source_months).all() and previous.isin(source_months).all():
        st.markdown("---")
        st.header("Where did the growth come from?")
        origin_story(filtered, previous, current, popup)
        st.markdown("---")
        st.header("Which brands are worth a conversation?")
        brand_story(filtered, market, months, previous, current, popup)
    else:
        st.info("The workbook lacks the prior months required for a matched sourcing and brand comparison.")

    st.markdown("---")
    st.header("What should the investor do next?")
    st.caption("Recommendations from the original 2015–2025 market analysis")
    cards = st.columns(3)
    for col, title, insight in zip(cards,
            ["Prioritize inventory research", "Compare sourcing options", "Start brand conversations"],
            ["**SUVs** reached **39.2%** of 2025 sales. Compare models across price tiers before setting opening inventory.",
             "**Domestic SUVs** contributed **76%** of net SUV growth in 2025. Domestic compacts still made up **64.4%** of their segment.",
             "**Nissan, KIA and Mazda** are starting points for partner discussions. Verify territory, margin and supply before committing capital."]):
        with col.container(border=True):
            st.markdown(f"**{title}**")
            st.markdown(insight)
    st.caption("National reported units support a shortlist. Local demand and dealer economics determine the investment case.")
    if st.button("Read sources and limitations", key="methods_button"):
        popup.append((methods_popup, ()))
    if popup:
        dialog, args = popup[0]
        dialog(*args)


if __name__ == "__main__":
    main()
