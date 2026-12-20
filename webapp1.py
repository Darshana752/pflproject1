"""
PFL Work-Plan Scheduler - web version of the desktop GUI (Streamlit).
Uses all the logic of pflapp2.py (keep it and pfl_schedule_fast1.lp in the same folder).

Run locally :  streamlit run web_app.py
"""
import datetime as dt
import html
import io
import os
import tempfile
import time

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

import pflapp2 as P

INK, MUTED, CARD, LINE = P.INK, P.MUTED, P.CARD, P.LINE
ACCENT, GOOD, HEAD = P.ACCENT, P.GOOD, P.HEAD
NO_CUST = P.NO_CUST

st.set_page_config(page_title="PFL Work-Plan Scheduler", layout="wide",
                   initial_sidebar_state="expanded")

st.markdown(f"""
<style>
.block-container {{padding-top: 1rem; max-width: 1500px;}}
.hdr {{background:{HEAD}; padding:14px 22px; border-radius:10px; margin-bottom:14px;}}
.hdr h1 {{color:white; font-size:26px; margin:0; padding:0;}}
.hdr p {{color:#9FB0D3; margin:2px 0 0 0; font-size:13px;}}
.kpis {{display:flex; gap:12px; margin-bottom:10px;}}
.kpi {{flex:1; background:{CARD}; border:1px solid {LINE}; border-radius:8px; display:flex;}}
.kpi .bar {{width:5px; border-radius:8px 0 0 8px;}}
.kpi .in {{padding:8px 14px;}}
.kpi .v {{font-size:26px; font-weight:700; color:{INK}; line-height:1.15;}}
.kpi .c {{font-size:12px; color:{MUTED};}}
.chip {{display:inline-block; padding:4px 11px; margin:0 6px 6px 0; border-radius:4px;
        font-size:12px; font-weight:700;}}
.cards {{display:flex; gap:8px; margin:6px 0 12px 0; flex-wrap:wrap;}}
.mc {{flex:1; min-width:130px; background:#F7F9FC; border:1px solid {LINE}; border-radius:6px;
      padding:8px 12px;}}
.mc .n {{font-weight:700; color:{INK}; font-size:13px; display:flex; justify-content:space-between;}}
.mc .n span {{font-weight:400; color:{MUTED}; font-size:11px;}}
.mc .h {{font-size:18px; font-weight:700; color:{INK}; margin-top:6px;}}
.mc .s {{font-size:11px; color:{MUTED};}}
.mc .st {{display:flex; height:9px; background:#E3E8F2; margin-top:7px; border-radius:2px;
          overflow:hidden;}}
</style>
""", unsafe_allow_html=True)

# ---------------------------------------------------------------- password
try:
    _pw = st.secrets["APP_PASSWORD"]
except Exception:
    _pw = None
if _pw:
    if st.sidebar.text_input("Password", type="password") != _pw:
        st.info("Enter the password in the sidebar to continue.")
        st.stop()


# ------------------------------------------------------------------ state
@st.cache_resource
def get_machines():
    return P.load_machines()


try:
    MACHINES = get_machines()
except Exception as e:                      # pylint: disable=broad-exception-caught
    st.error(f"Clingo problem: {e}")
    st.stop()

S = st.session_state
S.setdefault("headers", list(P.FORM_HEADERS) if hasattr(P, "FORM_HEADERS") else [
    "New S/O Number", "Order Type", "Quantity", "NOC", "REFFERANCE", "CUSTOMER",
    "DELIVERY DATE TO Rotary", "Colours", "Fixed Machine", "Minute for full job"])
S.setdefault("orders", [])
S.setdefault("plan_rows", [])
S.setdefault("summary", [])
S.setdefault("skipped", [])
S.setdefault("status", "Import your order sheet (CSV / XLSX) or add orders, "
                       "then press Generate work plan.")


def reset_plan():
    S.plan_rows, S.summary, S.skipped = [], [], []
    S.xlsx = None


def cust_of(o):
    return o["customer"] or NO_CUST


def machine_labels():
    return [P.machine_label(m) for m in MACHINES]


# ---------------------------------------------------------------- sidebar
sb = st.sidebar
sb.header("Orders")
up = sb.file_uploader("Import CSV / XLSX", type=["csv", "xlsx", "xlsm"])
sheet = None
tmp_path = None
if up is not None:
    tmp_path = os.path.join(tempfile.gettempdir(),
                            f"pfl_{abs(hash(up.name))}_{up.name}")
    with open(tmp_path, "wb") as fh:
        fh.write(up.getbuffer())
    if up.name.lower().endswith((".xlsx", ".xlsm")):
        try:
            names = P.xlsx_sheets(tmp_path)
            if len(names) > 1:
                sheet = sb.selectbox("Sheet that holds the orders", names)
        except Exception as e:              # pylint: disable=broad-exception-caught
            sb.error(str(e))
    _key = (up.name, up.size, sheet)
    if S.get("loaded_key") != _key:          # load automatically when a file is chosen
        try:
            headers, rows = P.read_table(tmp_path, sheet)
            S.headers = headers
            S.orders = [P.make_order(r) for r in rows]
            reset_plan()
            S.loaded_key = _key
            S.status = f"{len(S.orders)} orders loaded."
        except Exception as e:              # pylint: disable=broad-exception-caught
            sb.error(f"Import failed: {e}")

with sb.expander("+  Add an order"):
    custs = sorted({o["customer"] for o in S.orders if o["customer"]})
    with st.form("add_order", clear_on_submit=True):
        f_so = st.text_input("S/O number")
        f_type = st.selectbox("Order type", list(P.PRIORITY), index=3)
        f_ref = st.text_input("Reference")
        f_cust = st.text_input(
            "Customer", help="Existing: " + ", ".join(custs[:6]))
        f_qty = st.text_input("Quantity")
        f_noc = st.text_input("NOC (changes)")
        f_due = st.text_input("Delivery to rotary (YYYY-MM-DD)")
        f_col = st.text_input("Colours (blank = 2)")
        f_fix = st.selectbox("Fixed machine", [""] + machine_labels())
        f_min = st.text_input("Minutes for full job (optional)")
        if st.form_submit_button("Add order"):
            if not f_so.strip() or not f_ref.strip():
                st.error("S/O number and Reference are required.")
            else:
                row = {"New S/O Number": f_so.strip(), "Order Type": f_type,
                       "Quantity": f_qty.strip(), "NOC": f_noc.strip(),
                       "REFFERANCE": f_ref.strip(), "CUSTOMER": f_cust.strip(),
                       "DELIVERY DATE TO Rotary": f_due.strip(), "Colours": f_col.strip(),
                       "Fixed Machine": f_fix, "Minute for full job": f_min.strip()}
                for k in row:
                    if k not in S.headers:
                        S.headers.append(k)
                S.orders.append(P.make_order(row))
                reset_plan()
                S.status = f"Added {f_so.strip()}."

sb.divider()
limit = sb.number_input("Time limit (s)", 1, 600, P.DEFAULT_LIMIT)
sb.subheader("Work window")
win_hours = sb.number_input("Hours to display", 1, 168, 24)
start_date = sb.date_input("Start date", dt.date.today())
start_time = sb.time_input("Start time", dt.time(6, 0))
run = sb.button("\u25B6  Generate work plan",
                type="primary", use_container_width=True)
if sb.button("Clear all orders", use_container_width=True):
    S.orders = []
    reset_plan()
    S.status = "Cleared."

# ---------------------------------------------------------------- solving
if run:
    if not S.orders:
        st.warning("Add or import some orders first.")
    else:
        errs, planned, refs = P.prepare(S.orders, MACHINES)
        if errs:
            st.error("Please fix first:\n\n" +
                     "\n".join(f"- {e}" for e in errs[:15]))
        elif not planned:
            st.info("All orders are on hold / woven / bulk - nothing to plan.")
        else:
            t0 = time.time()
            with st.spinner("Clingo is planning ..."):
                try:
                    out = P.solve(planned, refs, MACHINES, int(limit))
                except Exception as e:      # pylint: disable=broad-exception-caught
                    out = None
                    st.error(f"Clingo error: {e}")
            if out is None:
                S.status = "No valid plan exists (unsatisfiable)."
            else:
                S.plan_rows, S.summary = P.build_plan(
                    planned, out["assign"], MACHINES)
                S.skipped = [o for o in S.orders if o["skip"]]
                S.xlsx = None
                flag = "optimal" if out["optimal"] else "balanced"
                S.status = (f"Plan ready in {time.time() - t0:.1f} s ({flag}): "
                            f"{len(S.plan_rows)} orders on "
                            f"{sum(1 for s in S.summary if s['sos'])} machines, "
                            f"{len(S.skipped)} not planned.")

# ------------------------------------------------------------ derived data
COLOURS = P.make_palette({cust_of(o) for o in S.orders})
counts = {}
for o in S.orders:
    counts[cust_of(o)] = counts.get(cust_of(o), 0) + 1


def colour_of(name):
    return COLOURS.get(name, P.NO_CUST_COLOUR)


# ------------------------------------------------------------------ header
st.markdown("""<div class="hdr"><h1>PFL Work-Plan Scheduler</h1>
<p>Rotary printing machines &nbsp;-&nbsp; planned with Clingo (ASP)</p></div>""",
            unsafe_allow_html=True)

# KPI cards
n_orders = len(S.orders)
n_plan = sum(1 for o in S.orders if not o["skip"])
hrs_total = sum(p["order"]["minutes"] for p in S.plan_rows) / 60
kpis = [("Orders loaded", str(n_orders), ACCENT),
        ("Orders to plan", str(n_plan), GOOD),
        ("Customers", str(len(counts)), "#B07AA1"),
        ("Planned hours",
         f"{hrs_total:,.0f} h" if S.plan_rows else "-", "#F28E2B"),
        ("Machines in use",
         f"{sum(1 for s in S.summary if s['sos'])} / {len(MACHINES)}" if S.plan_rows else "-",
         "#E15759")]
st.markdown('<div class="kpis">' + "".join(
    f'<div class="kpi"><div class="bar" style="background:{c}"></div>'
    f'<div class="in"><div class="v">{v}</div><div class="c">{cap}</div></div></div>'
    for cap, v, c in kpis) + "</div>", unsafe_allow_html=True)

# customer legend + filter
if counts:
    st.markdown("".join(
        f'<span class="chip" style="background:{colour_of(n)};color:{P.text_on(colour_of(n))}">'
        f'{n} &nbsp; {counts[n]}</span>'
        for n in sorted(counts, key=lambda n: (n == NO_CUST, n))), unsafe_allow_html=True)
    fc1, fc2 = st.columns([1, 3])
    cust_filter = fc1.selectbox("Filter by customer", ["All customers"] + sorted(counts),
                                label_visibility="collapsed")
    fc2.caption("Pick a customer to filter every tab.")
    cust_filter = None if cust_filter == "All customers" else cust_filter
else:
    cust_filter = None
    st.caption("Customers appear here once orders are loaded.")

if S.summary:
    st.success(S.status)
    st.dataframe(pd.DataFrame([{
        "Machine": P.machine_label(s["machine"]), "Colours": s["cap"],
        "References": s["refs"], "SOs": s["sos"],
        "Hours": round(s["minutes"] / 60, 1)} for s in S.summary]),
        use_container_width=True, hide_index=True)
else:
    st.caption(S.status)


def passes(o, text=""):
    if cust_filter not in (None, cust_of(o)):
        return False
    return not text or text.lower() in f"{o['so']} {o['ref']} {o['customer']} {o['otype']}".lower()


def tint_df(df, custs):
    if len(df) > 1500:                       # styling huge tables is slow
        return df
    bg = {i: P.blend(colour_of(c), "#FFFFFF", 0.78)
          for i, c in zip(df.index, custs)}
    return df.style.apply(
        lambda r: [f"background-color:{bg[r.name]};color:#1F2A44"] * len(r), axis=1)


view_plan = [p for p in S.plan_rows if cust_filter in (
    None, cust_of(p["order"]))]

_base = ["Orders", "Work plan", "Machine charts",
         "Timeline", "Not planned", "24-hour plan"]
_shown = (["24-hour plan", "Work plan", "Machine charts", "Timeline", "Orders", "Not planned"]
          if S.plan_rows else _base)
_t = dict(zip(_shown, st.tabs(_shown)))
tabs = [_t[n] for n in _base]

# ------------------------------------------------------------------ Orders
with tabs[0]:
    text = st.text_input("Search", key="s_orders",
                         placeholder="SO, reference, customer ...")
    rows = [o for o in S.orders if passes(o, text)]
    if rows:
        df = pd.DataFrame([{
            "SO": o["so"], "Type": o["otype"], "Qty": o["qty"], "NOC": o["noc"],
            "Reference": o["ref"], "Customer": o["customer"], "Delivery": o["due_txt"],
            "Colours": o["colours_raw"] or f"({P.DEFAULT_COLOURS})", "Fixed": o["fixed_raw"],
            "Min": o["minutes"], "Status": o["skip"] or "to plan"} for o in rows])
        st.dataframe(tint_df(df, [cust_of(o) for o in rows]), use_container_width=True,
                     height=520, hide_index=True)
        if st.button("Delete the orders shown above"):
            shown = {id(o) for o in rows}
            S.orders = [o for o in S.orders if id(o) not in shown]
            reset_plan()
            st.rerun()
    else:
        st.info("No orders yet - import a file or add an order in the sidebar.")

# --------------------------------------------------------------- Work plan
with tabs[1]:
    c1, c2 = st.columns([2, 1])
    text = c1.text_input("Search", key="s_plan",
                         placeholder="SO, reference, customer ...")
    want = c2.selectbox("Machine", ["All machines"] + machine_labels())
    rows = [p for p in S.plan_rows if passes(p["order"], text)
            and (want == "All machines" or P.machine_label(p["machine"]) == want)]
    if rows:
        df = pd.DataFrame([{
            "Machine": P.machine_label(p["machine"]), "Seq": p["seq"], "SO": p["order"]["so"],
            "Type": p["order"]["otype"], "Qty": p["order"]["qty"], "NOC": p["order"]["noc"],
            "Reference": p["order"]["ref"], "Customer": p["order"]["customer"],
            "Delivery": p["order"]["due_txt"], "Min": p["order"]["minutes"],
            "Cum hrs": p["cum_hours"]} for p in rows])
        st.dataframe(tint_df(df, [cust_of(p["order"]) for p in rows]),
                     use_container_width=True, height=560, hide_index=True)
    else:
        st.info("Press Generate work plan in the sidebar.")

    if S.plan_rows:
        if st.button("Prepare Excel export"):
            heads, xrows = P.export_table(S.plan_rows, S.skipped, S.headers)
            ms = list(MACHINES)
            data = {}
            for p in S.plan_rows:
                data.setdefault(cust_of(p["order"]), {m: 0.0 for m in ms})[p["machine"]] += \
                    p["order"]["minutes"] / 60
            matrix = (["Customer"] + [P.machine_label(m) for m in ms] + ["Total hours"],
                      [[c] + [round(data[c][m], 1) for m in ms]
                       + [round(sum(data[c].values()), 1)]
                       for c in sorted(data, key=lambda n: (n == NO_CUST, n))])
            out_path = os.path.join(
                tempfile.gettempdir(), "PFL_work_plan.xlsx")
            P.write_table(out_path, heads, xrows,
                          tint=lambda c: P.blend(
                              colour_of(c or NO_CUST), "#FFFFFF", 0.78),
                          matrix=matrix)
            with open(out_path, "rb") as fh:
                S.xlsx = fh.read()
        if S.get("xlsx"):
            st.download_button("Download plan (.xlsx, coloured by customer)", S.xlsx,
                               file_name="PFL_work_plan.xlsx", type="primary",
                               mime="application/vnd.openxmlformats-officedocument."
                                    "spreadsheetml.sheet")

# ---------------------------------------------------------- Machine charts
with tabs[2]:
    if not S.plan_rows:
        st.info("Generate a work plan to see the machine charts.")
    else:
        hrs = {m: 0.0 for m in MACHINES}
        cust = {m: {} for m in MACHINES}
        cnt = {m: [0, set()] for m in MACHINES}
        for p in view_plan:
            m, o = p["machine"], p["order"]
            h = o["minutes"] / 60
            hrs[m] += h
            c = cust_of(o)
            cust[m][c] = cust[m].get(c, 0) + h
            cnt[m][0] += 1
            cnt[m][1].add(o["ref_key"])
        top = max(max(hrs.values()), 0.1)
        cards = []
        allstack = {}
        for m in MACHINES:
            for c, v in cust[m].items():
                allstack[c] = allstack.get(c, 0) + v
        entries = [("All machines", "", sum(hrs.values()), len(view_plan),
                    len({p["order"]["ref_key"] for p in view_plan}), allstack,
                    max(sum(hrs.values()), 0.1))]
        for m in MACHINES:
            entries.append((P.machine_label(m), f"{MACHINES[m]}-colour", hrs[m], cnt[m][0],
                            len(cnt[m][1]), cust[m], top))
        for name, sub, h, n, r, stack, full in entries:
            seg = "".join(
                f'<div style="width:{100 * v / full:.2f}%;background:{colour_of(c)}"></div>'
                for c, v in sorted(stack.items(), key=lambda kv: -kv[1]))
            cards.append(f'<div class="mc"><div class="n">{name}<span>{sub}</span></div>'
                         f'<div class="h">{h:,.1f} h</div>'
                         f'<div class="s">{P.plural(r, "ref")} - {P.plural(n, "SO")}</div>'
                         f'<div class="st">{seg}</div></div>')
        st.markdown('<div class="cards">' + "".join(cards) +
                    "</div>", unsafe_allow_html=True)

        pick = st.radio("Show charts for", ["All machines"] + machine_labels(),
                        horizontal=True)
        sel = None if pick == "All machines" else next(
            m for m in MACHINES if P.machine_label(m) == pick)

        left, right = st.columns(2)

        # customer-wise hours
        fig = go.Figure()
        if sel is None:
            order_m = [m for m in MACHINES if cust[m]]
            ylab = [P.machine_label(m) for m in order_m]
            for c in sorted(allstack, key=lambda n: -allstack[n]):
                fig.add_bar(name=c, orientation="h", y=ylab,
                            x=[cust[m].get(c, 0) for m in order_m],
                            marker_color=colour_of(c),
                            hovertemplate=f"{c}<br>%{{y}}: %{{x:.1f}} h<extra></extra>")
            fig.update_layout(barmode="stack")
            title = "Customer-wise hours - every machine"
        else:
            items = sorted(cust[sel].items(), key=lambda kv: kv[1])
            fig.add_bar(orientation="h", y=[c for c, _ in items], x=[v for _, v in items],
                        marker_color=[colour_of(c) for c, _ in items],
                        hovertemplate="%{y}: %{x:.1f} h<extra></extra>")
            title = f"Customer-wise hours - {pick}"
        fig.update_layout(title=title, height=max(380, 60 + 38 * len(fig.data[0].y)),
                          margin=dict(l=10, r=10, t=50, b=30), xaxis_title="hours",
                          plot_bgcolor="white", legend=dict(orientation="h", y=-0.15))
        fig.update_yaxes(autorange="reversed" if sel is None else True)
        left.plotly_chart(fig, use_container_width=True)

        # reference-wise hours
        groups = {}
        for p in view_plan:
            if sel is not None and p["machine"] != sel:
                continue
            o = p["order"]
            g = groups.setdefault((p["machine"], o["ref_key"]),
                                  {"ref": o["ref"], "c": {}, "n": 0})
            g["c"][cust_of(o)] = g["c"].get(cust_of(o), 0) + o["minutes"] / 60
            g["n"] += 1
        ordered = sorted(groups.items(), key=lambda kv: -
                         sum(kv[1]["c"].values()))
        shown = ordered[:25] if sel is None else ordered
        labels = [f"{g['ref']}" + (f"  ({P.machine_label(m)})" if sel is None else "")
                  for (m, _), g in shown]
        fig2 = go.Figure()
        for c in sorted({c for _, g in shown for c in g["c"]}):
            fig2.add_bar(name=c, orientation="h", y=labels,
                         x=[g["c"].get(c, 0) for _, g in shown], marker_color=colour_of(c),
                         hovertemplate=f"{c}<br>%{{y}}: %{{x:.1f}} h<extra></extra>")
        fig2.update_layout(
            barmode="stack", height=max(380, 60 + 30 * len(labels)),
            title="Reference-wise hours - top 25" if sel is None
            else f"Reference-wise hours - {pick}",
            margin=dict(l=10, r=10, t=50, b=30), xaxis_title="hours",
            plot_bgcolor="white", legend=dict(orientation="h", y=-0.15))
        fig2.update_yaxes(autorange="reversed")
        right.plotly_chart(fig2, use_container_width=True)

# ---------------------------------------------------------------- Timeline
with tabs[3]:
    if not S.plan_rows:
        st.info("Generate a work plan to see the machine timeline.")
    else:
        st.caption(
            "Each block is one sales order, coloured by customer. Hover for details.")
        start, cursor = {}, {m: 0.0 for m in MACHINES}
        for p in S.plan_rows:
            start[id(p)] = cursor[p["machine"]]
            cursor[p["machine"]] += p["order"]["minutes"] / 60
        per_c = {}
        for p in S.plan_rows:
            per_c.setdefault(cust_of(p["order"]), []).append(p)
        fig = go.Figure()
        for c, plist in per_c.items():
            dim = cust_filter not in (None, c)
            col = P.blend(colour_of(c), "#FFFFFF",
                          0.82) if dim else colour_of(c)
            fig.add_bar(
                name=c, orientation="h", showlegend=not dim,
                y=[P.machine_label(p["machine"]) for p in plist],
                x=[p["order"]["minutes"] / 60 for p in plist],
                base=[start[id(p)] for p in plist],
                marker=dict(color=col, line=dict(color="white", width=1)),
                text=[p["order"]["so"] if not dim else "" for p in plist],
                textposition="inside", insidetextanchor="middle",
                textfont=dict(size=9),
                customdata=[[p["order"]["so"], p["order"]["otype"] or "NORMAL",
                             p["order"]["ref"], c, p["order"]["minutes"],
                             p["order"]["minutes"] / 60, p["order"]["due_txt"] or "-"]
                            for p in plist],
                hovertemplate=("<b>%{customdata[0]}</b> (%{customdata[1]})<br>"
                               "%{customdata[2]}<br>%{customdata[3]}<br>"
                               "%{customdata[4]} min (%{customdata[5]:.1f} h)<br>"
                               "Due: %{customdata[6]}<extra></extra>"))
        fig.update_layout(
            barmode="overlay", height=120 + 80 * len(MACHINES),
            margin=dict(l=10, r=10, t=30, b=40), plot_bgcolor="white",
            xaxis=dict(title="hours from start", gridcolor="#E6EAF2",
                       rangeslider=dict(visible=True)),
            yaxis=dict(autorange="reversed", categoryorder="array",
                       categoryarray=[P.machine_label(m) for m in MACHINES]),
            legend=dict(orientation="h", y=-0.35))
        st.plotly_chart(fig, use_container_width=True)

# ------------------------------------------------------------- Not planned
with tabs[4]:
    rows = [o for o in S.skipped if cust_filter in (None, cust_of(o))]
    if rows:
        df = pd.DataFrame([{"SO": o["so"], "Reference": o["ref"], "Customer": o["customer"],
                            "Reason": o["skip"]} for o in rows])
        st.dataframe(tint_df(df, [cust_of(o) for o in rows]), use_container_width=True,
                     hide_index=True)
    else:
        st.info("Orders on HOLD / woven / screen / bulk appear here after planning.")

# ----------------------------------------------------------- 24-hour plan
with tabs[5]:
    W = int(win_hours)
    win_min = W * 60
    t0 = dt.datetime.combine(start_date, start_time)
    if not S.plan_rows:
        st.info("Generate a work plan to see the work for the first "
                f"{W} hours.")
    else:
        st.caption(f"Work each machine runs from {t0:%a %d %b %H:%M} for {W} hours "
                   f"(until {t0 + dt.timedelta(minutes=win_min):%a %d %b %H:%M}), "
                   "in plan order.")
        cum = {m: 0 for m in MACHINES}
        used = {m: 0 for m in MACHINES}
        items = []
        for p in S.plan_rows:
            m, o = p["machine"], p["order"]
            a = cum[m]
            b = a + o["minutes"]
            cum[m] = b
            if a >= win_min:
                continue
            inwin = min(b, win_min) - a
            used[m] += inwin
            items.append({"p": p, "a": a, "b": b, "in": inwin})

        pick = st.selectbox(
            "Machine", ["All machines"] + machine_labels(), key="w24_m")
        shown = [x for x in items
                 if (pick == "All machines" or P.machine_label(x["p"]["machine"]) == pick)
                 and cust_filter in (None, cust_of(x["p"]["order"]))]

        # machine cards: hours used inside the window
        cards = []
        for m in MACHINES:
            pct = min(100.0, 100 * used[m] / win_min)
            cards.append(
                f'<div class="mc"><div class="n">{P.machine_label(m)}'
                f'<span>{MACHINES[m]}-colour</span></div>'
                f'<div class="h">{used[m] / 60:.1f} / {W} h</div>'
                f'<div class="s">{pct:.0f}% busy - '
                f'{sum(1 for x in items if x["p"]["machine"] == m)} SO</div>'
                f'<div class="st"><div style="width:{pct:.1f}%;background:{GOOD}"></div></div>'
                '</div>')
        st.markdown('<div class="cards">' + "".join(cards) +
                    "</div>", unsafe_allow_html=True)

        # HTML timeline (no extra JavaScript needed)
        step = 1 if W <= 12 else 2 if W <= 24 else 4 if W <= 48 else 12 if W <= 96 else 24
        axis = ""
        k = 0
        while k <= W:
            tt = t0 + dt.timedelta(hours=k)
            lab = f"{tt:%H:%M}" if tt.hour or k == 0 else f"{tt:%d %b}"
            axis += (f'<div style="position:absolute;left:{100 * k / W:.2f}%;top:0;'
                     f'font-size:10px;color:{MUTED};transform:translateX(-50%)">{lab}</div>')
            k += step
        grid = "".join(
            f'<div style="position:absolute;left:{100 * k / W:.2f}%;top:0;bottom:0;'
            f'border-left:1px solid #E6EAF2"></div>' for k in range(0, W + 1, step))
        g = [f'<div style="display:flex;margin-bottom:4px"><div style="width:90px"></div>'
             f'<div style="position:relative;flex:1;height:16px">{axis}</div></div>']
        for m in MACHINES:
            if pick != "All machines" and P.machine_label(m) != pick:
                continue
            blocks = ""
            for x in items:
                if x["p"]["machine"] != m:
                    continue
                o = x["p"]["order"]
                c = cust_of(o)
                dim = cust_filter not in (None, c)
                col = P.blend(colour_of(c), "#FFFFFF",
                              0.82) if dim else colour_of(c)
                left = 100 * x["a"] / win_min
                wd = max(100 * x["in"] / win_min, 0.3)
                tip = html.escape(
                    f"{o['so']} ({o['otype'] or 'NORMAL'})\n{o['ref']}\n{c}\n"
                    f"{t0 + dt.timedelta(minutes=x['a']):%d %b %H:%M} - "
                    f"{t0 + dt.timedelta(minutes=x['b']):%d %b %H:%M}  ({o['minutes']} min)")
                txt = html.escape(o["so"]) if wd > 6 and not dim else ""
                blocks += (f'<div title="{tip}" style="position:absolute;left:{left:.2f}%;'
                           f'width:{wd:.2f}%;top:0;bottom:0;background:{col};'
                           f'border-right:1px solid white;overflow:hidden;font-size:10px;'
                           f'line-height:34px;text-align:center;white-space:nowrap;'
                           f'color:{P.text_on(col)}">{txt}</div>')
            g.append(
                f'<div style="display:flex;align-items:center;margin-bottom:6px">'
                f'<div style="width:90px;font-weight:700;color:{INK};font-size:13px">'
                f'{P.machine_label(m)}<br><span style="font-weight:400;font-size:10px;'
                f'color:{MUTED}">{MACHINES[m]}-colour</span></div>'
                f'<div style="position:relative;flex:1;height:34px;background:#F3F5F9;'
                f'border-radius:3px">{grid}{blocks}</div></div>')
        st.markdown('<div style="background:white;border:1px solid ' + LINE +
                    ';border-radius:8px;padding:12px 14px">' +
                    "".join(g) + "</div>",
                    unsafe_allow_html=True)
        st.caption("Hover a block for details. Colours show customers.")

        # work list
        if shown:
            df = pd.DataFrame([{
                "Machine": P.machine_label(x["p"]["machine"]), "Seq": x["p"]["seq"],
                "SO": x["p"]["order"]["so"], "Type": x["p"]["order"]["otype"],
                "Reference": x["p"]["order"]["ref"], "Customer": x["p"]["order"]["customer"],
                "Start": f"{t0 + dt.timedelta(minutes=x['a']):%a %d %b %H:%M}",
                "End": f"{t0 + dt.timedelta(minutes=x['b']):%a %d %b %H:%M}",
                "Min": x["p"]["order"]["minutes"],
                "In window": "full" if x["b"] <= win_min
                else f"part ({x['in']} of {x['p']['order']['minutes']} min)",
                "Delivery": x["p"]["order"]["due_txt"]} for x in shown])
            st.dataframe(tint_df(df, [cust_of(x["p"]["order"]) for x in shown]),
                         use_container_width=True, height=480, hide_index=True)
            st.download_button(f"Download this {W}-hour list (.csv)",
                               df.to_csv(index=False).encode("utf-8-sig"),
                               file_name=f"PFL_{W}h_plan.csv", mime="text/csv")
        else:
            st.info("No work falls inside this window.")
