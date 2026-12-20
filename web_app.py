import os
import tempfile
import pandas as pd
import streamlit as st
import pfl_app as P

st.set_page_config(page_title="PFL Work-Plan Scheduler", layout="wide")
st.title("PFL Work-Plan Scheduler")

machines = P.load_machines()
limit = st.sidebar.number_input(
    "Time limit (seconds)", 1, 600, P.DEFAULT_LIMIT)
up = st.file_uploader("Order sheet", type=["csv", "xlsx", "xlsm"])

if up and st.button("Generate work plan", type="primary"):
    suffix = os.path.splitext(up.name)[1]
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as f:
        f.write(up.getbuffer())
        src = f.name
    try:
        headers, rows = P.read_table(src)
        orders = [P.make_order(r) for r in rows]
        errs, planned, refs = P.prepare(orders, machines)
        if errs:
            st.error("\n".join(errs[:15]))
            st.stop()
        out = P.solve(planned, refs, machines, int(limit))
        if out is None:
            st.error("No valid plan exists. Check Colours / Fixed machine.")
            st.stop()
        plan, summary = P.build_plan(planned, out["assign"], machines)
        skipped = [o for o in orders if o["skip"]]
        st.success(f"{len(plan)} orders planned "
                   f"({'optimal' if out['optimal'] else 'balanced'}), "
                   f"{len(skipped)} not planned.")

        st.subheader("Hours per machine")
        st.bar_chart(pd.DataFrame(
            {"Hours": {P.machine_label(s["machine"]): s["minutes"] / 60
                       for s in summary}}))

        st.subheader("Work plan")
        st.dataframe(pd.DataFrame([{
            "Machine": P.machine_label(p["machine"]), "Seq": p["seq"],
            "SO": p["order"]["so"], "Reference": p["order"]["ref"],
            "Customer": p["order"]["customer"], "Min": p["order"]["minutes"],
            "Cum hrs": p["cum_hours"]} for p in plan]),
            use_container_width=True)

        heads, xrows = P.export_table(plan, skipped, headers)
        outp = os.path.join(tempfile.gettempdir(), "PFL_work_plan.xlsx")
        P.write_table(outp, heads, xrows)
        with open(outp, "rb") as fh:
            st.download_button("Download plan (.xlsx)", fh.read(),
                               file_name="PFL_work_plan.xlsx")
    except Exception as e:
        st.error(str(e))
    finally:
        os.remove(src)
