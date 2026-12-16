"""ProjectPulse - project tracking & KPI dashboard (Streamlit).

Run:  streamlit run app.py
"""
from __future__ import annotations

from pathlib import Path

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

from pulse import metrics, report, risks
from pulse.data import WorkbookError, load_project

SAMPLE = Path(__file__).parent / "data" / "sample_project.xlsx"

BLUE, ORANGE, GREY = "#257de0", "#f47230", "#8c8c8c"
RAG_COLOR = {"Green": "#0aac23", "Amber": "#fbb315", "Red": "#dc3c3d"}
RAG_ICON = {"Green": "●", "Amber": "▲", "Red": "■"}
STATUS_COLOR = {
    "Complete": "#0aac23",
    "On Track": BLUE,
    "At Risk": "#fbb315",
    "Overdue": "#dc3c3d",
    "Not Started": "#c4c4c4",
}

st.set_page_config(page_title="ProjectPulse", page_icon="📊", layout="wide")
st.markdown(
    """
    <style>
      .block-container {padding-top: 1.6rem;}
      .rag {display:inline-block;padding:2px 12px;border-radius:12px;font-weight:600;font-size:0.9rem}
      div[data-testid="stMetricValue"] {font-size: 1.6rem;}
    </style>
    """,
    unsafe_allow_html=True,
)


def rag_badge(label: str, value: str) -> str:
    text = "#191919" if value == "Amber" else "#ffffff"
    return (f"<div style='margin-bottom:4px;color:#666;font-size:0.85rem'>{label}</div>"
            f"<span class='rag' style='background:{RAG_COLOR[value]};color:{text}'>{RAG_ICON[value]} {value}</span>")


@st.cache_data(show_spinner=False)
def _load(data: bytes | None):
    from io import BytesIO

    return load_project(BytesIO(data) if data else SAMPLE)


# ------------------------------------------------------------------ sidebar
with st.sidebar:
    st.header("ProjectPulse")
    st.caption("Project tracking, KPIs, risks and weekly status reporting from one Excel workbook.")
    upload = st.file_uploader("Project workbook (.xlsx)", type=["xlsx"], help="Same layout as the sample workbook.")
    try:
        project = _load(upload.getvalue() if upload else None)
    except WorkbookError as exc:
        st.error(str(exc))
        st.stop()
    if not upload:
        st.info("Showing the sample project (fictional data).")
    st.download_button("Download sample workbook", SAMPLE.read_bytes(), file_name="sample_project.xlsx")
    as_of = pd.Timestamp(st.date_input("Status date", project.status_date.date()))
    streams = list(dict.fromkeys(project.tasks["workstream"]))
    chosen = st.multiselect("Workstreams", streams, default=streams)

tasks = metrics.enrich_tasks(project.tasks, as_of)
assessed = risks.assess_risks(project.risks, tasks, as_of)
r_rag = risks.risk_rag(assessed)
summary = metrics.summarise(tasks, as_of, risk_rag=r_rag)
view = tasks[tasks["workstream"].isin(chosen)]

st.title(project.name)
st.caption(f"Status as of {as_of:%A, %d %B %Y}")

if not chosen:
    st.info("Select at least one workstream in the sidebar to see the dashboard.")
    st.stop()

tab_overview, tab_schedule, tab_kpi, tab_risk, tab_report = st.tabs(
    ["Overview", "Schedule", "KPI trends", "Risk register", "Status report"]
)

# ------------------------------------------------------------------ overview
with tab_overview:
    cols = st.columns(4)
    for col, (label, value) in zip(
        cols,
        [("Overall", summary.overall_rag), ("Schedule (SPI)", summary.schedule_rag),
         ("Cost (CPI)", summary.cost_rag), ("Risk", r_rag)],
    ):
        col.markdown(rag_badge(label, value), unsafe_allow_html=True)
    st.write("")
    m = st.columns(6)
    m[0].metric("% complete", f"{summary.pct_complete:.0%}", f"{summary.pct_complete - summary.planned_pct:+.0%} vs plan")
    m[1].metric("SPI", f"{summary.spi:.2f}", help="Earned value / planned value. Below 1 means behind schedule.")
    m[2].metric("CPI", f"{summary.cpi:.2f}", help="Earned value / actual cost. Below 1 means over budget.")
    m[3].metric("EAC (₹ lakh)", f"{summary.eac:.1f}", f"{summary.eac - summary.bac:+.1f} vs budget", delta_color="inverse")
    m[4].metric("Overdue / at risk", f"{summary.tasks_overdue} / {summary.tasks_at_risk}")
    m[5].metric("Forecast finish", f"{summary.forecast_finish:%d %b %y}", f"{summary.finish_slip_days:+d} days",
                delta_color="inverse")

    st.subheader("Workstreams")
    ws = metrics.workstream_summary(view)
    ws_show = ws[["Workstream", "Tasks", "Complete", "Overdue", "At Risk", "% Complete", "SPI", "CPI", "RAG"]].copy()
    ws_show["RAG"] = ws_show["RAG"].map(lambda v: f"{RAG_ICON[v]} {v}")
    st.dataframe(
        ws_show.style.format({"% Complete": "{:.0%}", "SPI": "{:.2f}", "CPI": "{:.2f}"}, na_rep="-")
        .map(lambda v: f"background-color:{RAG_COLOR[v.split()[-1]]}33", subset=["RAG"]),
        hide_index=True, use_container_width=True,
    )

    st.subheader("Needs attention")
    attention = view[view["status"].isin(["Overdue", "At Risk"])].sort_values("slip_days", ascending=False)
    if attention.empty:
        st.success("Nothing overdue or at risk.")
    cols = st.columns(3)
    for i, r in enumerate(attention.head(9).itertuples()):
        cols[i % 3].markdown(
            f"**{r.id} {r.task}** · {r.owner}  \n"
            f"<span style='color:{STATUS_COLOR[r.status]}'>■</span> {r.status} · "
            f"{r.pct_complete:.0%} done vs {r.planned_pct:.0%} planned · slip {r.slip_days:+d} d",
            unsafe_allow_html=True,
        )
    warn = assessed[assessed["early_warning"]]
    if len(warn):
        st.warning(f"{len(warn)} risk early warning(s) - see the Risk register tab.")

# ------------------------------------------------------------------ schedule
with tab_schedule:
    st.subheader("Gantt: forecast vs baseline")
    g = view.copy()
    g["label"] = g["id"] + "  " + g["task"]
    g["finish_bar"] = g["finish"] + pd.Timedelta(days=1)  # make finish day inclusive
    bars = g[~g["milestone"]]
    fig = px.timeline(
        bars, x_start="start", x_end="finish_bar", y="label", color="status",
        color_discrete_map=STATUS_COLOR, category_orders={"status": list(STATUS_COLOR)},
        hover_data={"owner": True, "pct_complete": ":.0%", "slip_days": True, "finish_bar": False, "label": False},
    )
    fig.update_traces(marker_line_color="white", marker_line_width=1)
    order = list(g.sort_values("baseline_start")["label"])
    fig.add_scatter(
        x=g["baseline_finish"], y=g["label"], mode="markers", name="Baseline finish",
        marker=dict(symbol="line-ns-open", size=14, color="#191919", line=dict(width=2)),
        hovertemplate="Baseline finish %{x|%d %b %Y}<extra></extra>",
    )
    ms = g[g["milestone"]]
    fig.add_scatter(
        x=ms["finish"], y=ms["label"], mode="markers", name="Milestone (forecast)",
        marker=dict(symbol="diamond", size=13, color=[STATUS_COLOR[s] for s in ms["status"]],
                    line=dict(color="#191919", width=1)),
        hovertemplate="%{y}<br>Forecast %{x|%d %b %Y}<extra></extra>",
    )
    fig.add_shape(type="line", x0=as_of, x1=as_of, y0=0, y1=1, yref="paper", line=dict(color="#dc3c3d", dash="dot"))
    fig.add_annotation(x=as_of, y=1.02, yref="paper", text="Status date", showarrow=False, font=dict(color="#dc3c3d"))
    fig.update_yaxes(categoryorder="array", categoryarray=order[::-1], title=None)
    fig.update_xaxes(title=None, showgrid=True, gridcolor="#eeeeee")
    fig.update_layout(height=34 * len(g) + 140, legend_title_text="", plot_bgcolor="white",
                      legend=dict(orientation="h", y=-0.06), margin=dict(l=10, r=10, t=30, b=10))
    st.plotly_chart(fig, use_container_width=True)

    st.subheader("Task list")
    st.dataframe(
        view[["id", "task", "workstream", "owner", "baseline_finish", "finish", "slip_days", "pct_complete",
              "planned_pct", "status", "depends_on"]]
        .rename(columns={"id": "ID", "task": "Task", "workstream": "Workstream", "owner": "Owner",
                         "baseline_finish": "Baseline finish", "finish": "Forecast finish", "slip_days": "Slip (d)",
                         "pct_complete": "% done", "planned_pct": "% planned", "status": "Status",
                         "depends_on": "Depends on"})
        .style.format({"% done": "{:.0%}", "% planned": "{:.0%}", "Baseline finish": "{:%d %b %y}",
                       "Forecast finish": "{:%d %b %y}"}),
        hide_index=True, use_container_width=True,
    )

# ------------------------------------------------------------------ KPI trends
with tab_kpi:
    k = project.kpis.copy()
    k["SPI"] = k["ev"] / k["pv"].where(k["pv"] > 0)
    k["CPI"] = k["ev"] / k["ac"].where(k["ac"] > 0)
    c1, c2 = st.columns(2)
    with c1:
        st.subheader("SPI and CPI by week")
        f = go.Figure()
        f.add_hrect(y0=metrics.GREEN_THRESHOLD, y1=1.15, fillcolor="#0aac23", opacity=0.07, line_width=0)
        f.add_hrect(y0=metrics.AMBER_THRESHOLD, y1=metrics.GREEN_THRESHOLD, fillcolor="#fbb315", opacity=0.10, line_width=0)
        f.add_hrect(y0=0.6, y1=metrics.AMBER_THRESHOLD, fillcolor="#dc3c3d", opacity=0.07, line_width=0)
        for name, color in (("SPI", BLUE), ("CPI", ORANGE)):
            f.add_scatter(x=k["week_ending"], y=k[name], name=name, mode="lines+markers",
                          line=dict(color=color, width=2), marker=dict(size=7),
                          hovertemplate=name + " %{y:.2f}<extra>%{x|%d %b}</extra>")
        f.update_layout(yaxis=dict(range=[0.7, 1.1], title="Index"), hovermode="x unified", plot_bgcolor="white",
                        height=340, margin=dict(l=10, r=10, t=10, b=10), legend=dict(orientation="h", y=1.08))
        st.plotly_chart(f, use_container_width=True)
        st.caption("Bands: green ≥ 0.95, amber ≥ 0.85, red below.")
    with c2:
        st.subheader("Earned value S-curve (₹ lakh)")
        f = go.Figure()
        for col, name, color, dash in (("pv", "Planned value", GREY, "dash"), ("ev", "Earned value", BLUE, "solid"),
                                       ("ac", "Actual cost", ORANGE, "solid")):
            f.add_scatter(x=k["week_ending"], y=k[col], name=name, mode="lines",
                          line=dict(color=color, width=2, dash=dash), hovertemplate="%{y:.1f}")
        f.update_layout(hovermode="x unified", plot_bgcolor="white", height=340, yaxis_title="₹ lakh",
                        margin=dict(l=10, r=10, t=10, b=10), legend=dict(orientation="h", y=1.08))
        st.plotly_chart(f, use_container_width=True)
    c3, c4 = st.columns(2)
    with c3:
        st.subheader("Task burn-up")
        f = go.Figure()
        f.add_scatter(x=k["week_ending"], y=k["tasks_planned"], name="Planned done", mode="lines",
                      line=dict(color=GREY, width=2, dash="dash", shape="hv"))
        f.add_scatter(x=k["week_ending"], y=k["tasks_done"], name="Actually done", mode="lines",
                      line=dict(color=BLUE, width=2, shape="hv"))
        f.update_layout(hovermode="x unified", plot_bgcolor="white", height=320, yaxis_title="Tasks",
                        margin=dict(l=10, r=10, t=10, b=10), legend=dict(orientation="h", y=1.08))
        st.plotly_chart(f, use_container_width=True)
    with c4:
        st.subheader("Open defects")
        f = go.Figure()
        f.add_bar(x=k["week_ending"], y=k["open_defects"], name="Open defects", marker_color=BLUE,
                  hovertemplate="%{y} open<extra>%{x|%d %b}</extra>")
        f.update_layout(plot_bgcolor="white", height=320, yaxis_title="Defects", bargap=0.35,
                        margin=dict(l=10, r=10, t=10, b=10), showlegend=False)
        st.plotly_chart(f, use_container_width=True)
        if len(k) >= 3 and k["open_defects"].iloc[-1] > k["open_defects"].iloc[-3]:
            st.caption("Open defects have grown for the last two weeks: closure rate is below the find rate.")
    with st.expander("KPI history table"):
        st.dataframe(k, hide_index=True, use_container_width=True)

# ------------------------------------------------------------------ risks
with tab_risk:
    open_risks = assessed[assessed["status"] != "Closed"]
    a, b, c = st.columns(3)
    a.metric("Open risks", len(open_risks))
    b.metric("High (score ≥ 15)", int((open_risks["rating"] == "High").sum()))
    c.metric("Early warnings", int(assessed["early_warning"].sum()))

    left, right = st.columns([2, 3])
    with left:
        st.subheader("Heat map")
        grid = risks.heatmap_counts(assessed)
        score = [[p * i for p in range(1, 6)] for i in range(5, 0, -1)]
        zone = [[2 if v >= risks.HIGH else 1 if v >= risks.MEDIUM else 0 for v in row] for row in score]
        f = go.Figure(go.Heatmap(
            z=zone, x=[1, 2, 3, 4, 5], y=[5, 4, 3, 2, 1], text=grid.values, texttemplate="%{text}",
            textfont=dict(size=13, color="#191919"), customdata=score, zmin=0, zmax=2,
            colorscale=[[0, "#d6f5db"], [0.5, "#fff1cc"], [1, "#f9d6d6"]],
            showscale=False, xgap=2, ygap=2, hovertemplate="P%{x} x I%{y} = %{customdata}<br>%{text}<extra></extra>",
        ))
        f.update_layout(xaxis_title="Probability", yaxis_title="Impact", height=360,
                        margin=dict(l=10, r=10, t=10, b=10), plot_bgcolor="white")
        st.plotly_chart(f, use_container_width=True)
    with right:
        st.subheader("Early warnings")
        for r in assessed[assessed["early_warning"]].itertuples():
            color = {"High": "#dc3c3d", "Medium": "#f18a59", "Low": "#0aac23"}[r.rating]
            st.markdown(
                f"<span style='color:{color}'>■</span> **{r.id} · {r.risk}** (score {r.score}, {r.status})  \n"
                f"⚠ {'; '.join(r.flags)}  \n"
                f"<span style='color:#666'>Mitigation: {r.mitigation} · due {r.mitigation_due:%d %b} · {r.owner}</span>",
                unsafe_allow_html=True,
            )
    st.subheader("Register")
    st.dataframe(
        assessed[["id", "risk", "category", "owner", "probability", "impact", "score", "rating", "status", "trend",
                  "mitigation_due", "linked_task"]]
        .rename(columns=lambda c: c.replace("_", " ").capitalize())
        .style.format({"Mitigation due": "{:%d %b %y}"}),
        hide_index=True, use_container_width=True,
    )

# ------------------------------------------------------------------ report
with tab_report:
    rep = report.build_report(project, as_of)
    st.subheader(f"Weekly status report · {as_of:%d %b %Y}")
    st.info(rep.headline)
    d1, d2 = st.columns(2)
    stem = f"status_report_{as_of:%Y-%m-%d}"
    d1.download_button("Download Excel report", report.to_excel(rep), file_name=f"{stem}.xlsx", use_container_width=True)
    d2.download_button("Download PDF report", report.to_pdf(rep), file_name=f"{stem}.pdf", use_container_width=True)

    def show(title, df):
        st.markdown(f"**{title}**")
        if df.empty:
            st.caption("None")
        else:
            st.dataframe(report._task_view(df).style.format(
                {"% Complete": "{:.0%}", "Baseline Finish": "{:%d %b}", "Forecast Finish": "{:%d %b}"}),
                hide_index=True, use_container_width=True)

    show("Completed in the last 2 weeks", rep.completed)
    show("Overdue / at-risk tasks", rep.issues)
    show("Coming up in the next 2 weeks", rep.upcoming)
    st.markdown("**Top risks with early warnings**")
    st.dataframe(report._risk_view(rep.top_risks).style.format({"Due": "{:%d %b}"}), hide_index=True,
                 use_container_width=True)
