# pylint: disable=missing-function-docstring,missing-class-docstring,missing-module-docstring
# pylint: disable=broad-exception-caught,raise-missing-from,too-many-locals,invalid-name
"""
PFL Department Work-Plan Scheduler  (Clingo / ASP + Python)

Reads the planner's order sheet (same columns as the manual PLAN sheet),
lets Clingo allocate every SO to one of the 7 printing machines, and writes
the plan back in the same sheet layout with the Machine column filled in.

Requirements :  pip install clingo          (optional: pip install openpyxl for .xlsx)
Run          :  python pfl_app.py           (keep pfl_schedule_fast.lp next to this file)
"""
import csv
import os
import queue
import re
import threading
import time
from datetime import datetime, date, time as dtime

HERE = os.path.dirname(os.path.abspath(__file__))


def _find_lp():
    """The ASP model: pfl_schedule_fast1.lp in the same folder as this script."""
    return os.path.join(HERE, "pfl_schedule_fast1.lp")


LP_FILE = _find_lp()

# ----------------------------------------------------------- settings ----
DEFAULT_COLOURS = 2          # used when the sheet has no "Colours" value
DEFAULT_MINUTES = 60         # used when no time can be worked out for an order
DEFAULT_SS = 15              # make-ready minutes ("ss" column) if blank
# Clingo works in coarse time units: total / this (speed)
TARGET_UNITS = 1500
DEFAULT_LIMIT = 2            # total seconds allowed for "Generate work plan"
MIN_PER_METRE = 0.06         # print time per metre (same factor as the sheet)
STD_PER_CHANGE = 5           # standard minutes per change (NOC x 5)
# sequencing on each machine: smaller = earlier
PRIORITY = {"SPEED": 0, "URGENT": 1, "CUSTOMER URGENCY": 2, "NORMAL": 3}
# values in these columns mean "do not plan on the printing machines"
SKIP_TOKENS = {"HOLD", "WOVEN", "SCREEN", "FROM BULK"}
SKIP_LABEL = {"HOLD": "HOLD", "WOVEN": "Woven", "SCREEN": "SCREEN",
              "FROM BULK": "FROM BULK", "NO BALANCE": "NO BALANCE"}
EXTRA_COLS = ["Machine", "Seq", "Plan Minutes", "Cum Hours"]

# header aliases (headers are compared ignoring case, spaces and symbols)
KEYS = {
    "so": ["newsonumber", "sonumber", "newso", "so", "salesorder"],
    "ref": ["refferance", "reference", "ref"],
    "otype": ["ordertype"],
    "qty": ["quantity", "qty"],
    "balance": ["balance"],
    "noc": ["noc", "noofchanges"],
    "customer": ["customer"],
    "due": ["deliverydatetorotary", "deliverydate", "due"],
    "cf": ["deliverydatetocutfold"],
    "cs": ["deliverydatecs"],
    "remarks": ["remarks", "comment"],
    "nom": ["noofm"],
    "tfo": ["timefororder"],
    "std": ["standardtime"],
    "ss": ["ss"],
    "mins": ["minuteforfulljob"],
    "colours": ["colours", "colors", "colour", "color", "noofcolours"],
    "fixed": ["fixedmachine", "fixed"],
}


# ------------------------------------------------------------ helpers ----
def norm(h):
    return re.sub(r"[^a-z0-9]", "", str(h).lower())


def clean(s):
    """Make a text safe inside an ASP string."""
    return str(s).replace("\\", "/").replace('"', "'").replace("\n", " ").strip()


def q(s):
    return '"' + clean(s) + '"'


def num(x):
    try:
        return float(str(x).replace(",", "").strip())
    except (ValueError, TypeError):
        return None


def parse_date(s):
    s = str(s).strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d", "%d.%m.%Y"):
        for t in (s, s[:10]):
            try:
                return datetime.strptime(t, fmt)
            except ValueError:
                pass
    return None


def machine_key(s):
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


def machine_label(name):
    m = re.fullmatch(r"r(\d+)", name)
    return f"R - {m.group(1)}" if m else name.upper()


def cell(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d") if v.time() == dtime(0, 0) else v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, dtime):
        return v.strftime("%H:%M:%S")
    if isinstance(v, float):
        return str(int(v)) if v == int(v) else str(round(v, 4))
    return str(v).strip()


# ------------------------------------------------------- reading files ----
def table_from_rows(rows):
    hdr_i = None
    for i, r in enumerate(rows[:10]):
        if any(norm(c) in ("refferance", "reference") for c in r if c is not None):
            hdr_i = i
            break
    if hdr_i is None:
        raise ValueError(
            "Could not find a header row containing 'REFFERANCE' (or 'Reference').")
    headers, keep, seen = [], [], {}
    for j, c in enumerate(rows[hdr_i]):
        h = cell(c)
        if not h:
            continue
        if h in seen:
            seen[h] += 1
            h = f"{h} ({seen[h]})"
        else:
            seen[h] = 1
        headers.append(h)
        keep.append(j)
    out = []
    for r in rows[hdr_i + 1:]:
        d = {h: (cell(r[j]) if j < len(r) else "")
             for h, j in zip(headers, keep)}
        if any(d.values()):
            out.append(d)
    return headers, out


def xlsx_sheets(path):
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True)
    return wb.sheetnames


def read_table(path, sheet=None):
    if path.lower().endswith((".xlsx", ".xlsm")):
        try:
            from openpyxl import load_workbook
        except ImportError:
            raise RuntimeError("Reading .xlsx needs openpyxl (pip install openpyxl) - "
                               "or save the sheet as CSV.")
        wb = load_workbook(path, data_only=True, read_only=True)
        ws = wb[sheet] if sheet else wb.worksheets[0]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
    else:
        rows = None
        for enc in ("utf-8-sig", "cp1252"):
            try:
                with open(path, newline="", encoding=enc) as fh:
                    rows = list(csv.reader(fh))
                break
            except UnicodeDecodeError:
                continue
        if rows is None:
            raise RuntimeError(
                "Could not read the CSV file (unknown encoding).")
    return table_from_rows(rows)


# --------------------------------------------------------- order model ----
def make_order(row):
    idx = {norm(h): h for h in row}

    def pick(key):
        for k in KEYS[key]:
            h = idx.get(k)
            if h is not None and str(row[h]).strip():
                return str(row[h]).strip()
        return ""

    so, ref = pick("so"), pick("ref")
    o = {"row": row, "so": so, "ref": ref,
         # "30 X 60MM" == "30X60 MM"
         "ref_key": re.sub(r"\s+", "", ref).upper(),
         "so_id": clean(so),
         "otype": pick("otype").upper(), "qty": pick("qty"), "noc": pick("noc"),
         "customer": pick("customer"), "due_txt": pick("due"),
         "due": parse_date(pick("due")),
         "colours_raw": pick("colours"), "fixed_raw": pick("fixed"), "skip": None}

    # orders that are not planned on the printing machines
    for k in ("due", "cf", "cs", "remarks", "nom"):
        v = pick(k).upper()
        if v in SKIP_TOKENS:
            o["skip"] = SKIP_LABEL[v]
            break
    bal = num(pick("balance"))
    if o["skip"] is None and bal is not None and bal <= 0:
        o["skip"] = SKIP_LABEL["NO BALANCE"]

    # job minutes: sheet value, else print time + changes + make-ready
    m = num(pick("mins"))
    if m:
        o["minutes"] = int(round(m))
    else:
        tfo = num(pick("tfo"))
        if tfo is None:
            metres = num(pick("nom"))
            if metres is None:
                mm = re.search(
                    r"(\d+(?:\.\d+)?)\s*[xX]\s*(\d+(?:\.\d+)?)\s*MM", ref, re.I)
                qty = num(pick("qty"))
                if mm and qty:
                    metres = qty * float(mm.group(2)) / 1000.0
            if metres is not None:
                tfo = metres * MIN_PER_METRE
        if tfo is None:
            o["minutes"] = DEFAULT_MINUTES
        else:
            noc = num(pick("noc")) or 1
            std = num(pick("std"))
            std = std if std is not None else STD_PER_CHANGE * noc
            ss = num(pick("ss"))
            ss = ss if ss is not None else DEFAULT_SS
            o["minutes"] = max(1, int(round(tfo + std + ss)))
    return o


def prepare(orders, machines):
    """Validate planned orders. Returns (errors, planned, refs)."""
    errors, seen, refs = [], set(), {}
    planned = [o for o in orders if not o["skip"]]
    maxcap = max(machines.values())
    for o in list(planned):
        if not o["so"] or not o["ref"]:
            errors.append("A row has no SO number or no reference.")
            planned.remove(o)
            continue
        if o["so_id"] in seen:
            errors.append(f"Duplicate SO number: {o['so']}")
        seen.add(o["so_id"])
        col = None
        if o["colours_raw"]:
            c = num(o["colours_raw"])
            if c is None or c != int(c) or not 1 <= int(c) <= maxcap:
                errors.append(f"{o['so']}: Colours must be a whole number 1-{maxcap} "
                              f"(got '{o['colours_raw']}').")
            else:
                col = int(c)
        fix = machine_key(o["fixed_raw"]) if o["fixed_raw"] else None
        if fix and fix not in machines:
            errors.append(
                f"{o['so']}: unknown fixed machine '{o['fixed_raw']}'.")
            fix = None
        r = refs.setdefault(
            o["ref_key"], {"text": o["ref"], "cols": set(), "fixed": set()})
        if col:
            r["cols"].add(col)
        if fix:
            r["fixed"].add(fix)
    for r in refs.values():
        if len(r["cols"]) > 1:
            errors.append(
                f"Reference {r['text']} has different Colours values {sorted(r['cols'])}.")
        if len(r["fixed"]) > 1:
            errors.append(
                f"Reference {r['text']} is pinned to different machines.")
        r["col"] = min(r["cols"]) if r["cols"] else DEFAULT_COLOURS
        r["fix"] = min(r["fixed"]) if r["fixed"] else None
        if r["fix"] and machines[r["fix"]] < r["col"]:
            errors.append(f"Reference {r['text']} needs {r['col']} colours but "
                          f"{machine_label(r['fix'])} has only {machines[r['fix']]}.")
    return errors, planned, refs


# --------------------------------------------------------------- Clingo ----
def _clingo():
    try:
        import clingo
        return clingo
    except ImportError:
        raise RuntimeError(
            "The 'clingo' package is missing.  Install it with:  pip install clingo")


def _check_lp():
    if not os.path.exists(LP_FILE):
        raise RuntimeError(
            f"ASP file not found:\n{LP_FILE}\n\n"
            "Put pfl_schedule_fast.lp in the same folder as pfl_app.py.")


def _new_control(args):
    """Create a clingo Control that collects the real error messages."""
    clingo = _clingo()
    msgs = []
    ctl = clingo.Control(args, logger=lambda code, text: msgs.append(text))
    return ctl, msgs


def _explain(e, msgs):
    """Turn Clingo's generic error into something readable."""
    detail = "\n".join(m for m in msgs if m)
    return RuntimeError(f"{e}\n\n{detail}" if detail else str(e))


_MACHINES = {}


def load_machines():
    """Read the machine list (name -> colours) from the .lp file."""
    if not _MACHINES:
        _check_lp()
        ctl, msgs = _new_control(["--warn=none"])
        try:
            ctl.load(LP_FILE)
            ctl.ground([("base", [])])
        except RuntimeError as e:
            raise _explain(e, msgs)
        found = {}
        ctl.solve(on_model=lambda m: found.update(
            {s.arguments[0].name: s.arguments[1].number
             for s in m.symbols(shown=True) if s.name == "machine"}))
        if not found:
            raise RuntimeError(
                "No machine(...) facts were found in:\n" + LP_FILE)

        def key(kv): return (kv[1], int(re.sub(r"\D", "", kv[0]) or 0), kv[0])
        _MACHINES.update(dict(sorted(found.items(), key=key)))
    return _MACHINES


def _ref_minutes(planned):
    tot = {}
    for o in planned:
        tot[o["ref_key"]] = tot.get(o["ref_key"], 0) + o["minutes"]
    return tot


def balance_hint(planned, refs, machines):
    """Fast starting allocation (greedy + local improvement).

    Every reference goes to the smallest machine size with enough colours (or its
    pinned machine); inside that size, work is spread as evenly as possible.
    Returns ({ref_key: machine} for ALL references, {machine: minutes}).
    """
    tot = _ref_minutes(planned)
    caps = sorted(set(machines.values()))
    loads = {m: 0 for m in machines}
    where, groups = {}, {}
    for key, r in refs.items():
        if r["fix"]:
            where[key] = r["fix"]
            loads[r["fix"]] += tot.get(key, 0)
        else:
            cap = next((c for c in caps if c >= r["col"]), caps[-1])
            groups.setdefault(cap, []).append(key)
    for cap, keys in groups.items():
        ms = [m for m, c in machines.items() if c == cap]
        for key in sorted(keys, key=lambda k: -tot.get(k, 0)):
            m = min(ms, key=loads.get)
            where[key] = m
            loads[m] += tot.get(key, 0)
        improved = True
        while improved:
            improved = False
            for key in keys:
                a, d = where[key], tot.get(key, 0)
                for m in ms:
                    if m != a and (loads[m] + d) ** 2 + (loads[a] - d) ** 2 \
                            < loads[m] ** 2 + loads[a] ** 2:
                        loads[a] -= d
                        loads[m] += d
                        where[key] = m
                        improved = True
                        break
    return where, loads


def _balance_cost(loads, machines):
    """Sum of squared minutes over the smallest machines (what the .lp minimises)."""
    small = min(machines.values())
    return sum(v * v for m, v in loads.items() if machines[m] == small)


def make_facts(planned, refs, machines):
    tot = _ref_minutes(planned)
    unit = max(1, -(-sum(tot.values()) // TARGET_UNITS))     # ceiling division
    hint, _ = balance_hint(planned, refs, machines)
    lines = []
    for key, r in refs.items():
        lines.append(f"ref_info({q(key)},{r['col']},{q(r['text'])}).")
        if r["fix"]:
            lines.append(f"ref_machine({q(key)},{r['fix']}).")
        else:
            lines.append(f"hint({q(key)},{hint[key]}).")
        lines.append(
            f"refdur({q(key)},{max(1, round(tot.get(key, 0) / unit))}).")
    for o in planned:
        lines.append(f"order({q(o['so_id'])},{q(o['ref_key'])}).")
    return "\n".join(lines) + "\n"


def solve(planned, refs, machines, time_limit=DEFAULT_LIMIT):
    """Ground + solve with Clingo.  Returns {'assign': {so_id: machine}, 'optimal': bool}.

    time_limit is the TOTAL time in seconds (preparing + grounding + searching).
    """
    _check_lp()
    t_start = time.time()
    where, hint_loads = balance_hint(planned, refs, machines)
    ctl, msgs = _new_control(
        ["--opt-mode=opt", "--warn=none", "--heuristic=Domain"])
    try:
        ctl.load(LP_FILE)
        ctl.add("base", [], make_facts(planned, refs, machines))
        ctl.ground([("base", [])])
    except RuntimeError as e:
        raise _explain(e, msgs)
    best = {}

    def on_model(m):
        best["syms"] = m.symbols(shown=True)
        best["cost"] = list(m.cost)

    remaining = max(0.5, time_limit - (time.time() - t_start))
    with ctl.solve(on_model=on_model, async_=True) as handle:
        if not handle.wait(remaining):
            handle.cancel()
        res = handle.get()
    if "syms" not in best and res.unsatisfiable:
        return None

    tot = _ref_minutes(planned)
    use_clingo = "syms" in best
    optimal = use_clingo and bool(res.exhausted)
    if use_clingo:
        batch = {s.arguments[0].string: s.arguments[1].name
                 for s in best["syms"] if s.name == "batch_on"}
        loads = {m: 0 for m in machines}
        for key, m in batch.items():
            loads[m] += tot.get(key, 0)
        # Clingo counts in coarse units: keep the greedy plan if it is better in real minutes.
        if _balance_cost(hint_loads, machines) < _balance_cost(loads, machines):
            use_clingo, optimal = False, False
    if not use_clingo:
        batch = where
    assign = {o["so_id"]: batch[o["ref_key"]] for o in planned}
    return {"assign": assign, "optimal": optimal, "cost": best.get("cost", [])}


# ------------------------------------------------------------- the plan ----
def build_plan(planned, assign, machines):
    """Sequence each machine: urgent/earliest-due references first, SOs of a reference together."""
    far = datetime.max

    def prio(o): return PRIORITY.get(o["otype"], 3)
    rows, summary = [], []
    for m, cap in machines.items():
        groups = {}
        for o in planned:
            if assign.get(o["so_id"]) == m:
                groups.setdefault(o["ref_key"], []).append(o)
        order = sorted(groups.values(), key=lambda g: (
            min(prio(o) for o in g), min(o["due"] or far for o in g), g[0]["ref"]))
        seq, cum = 0, 0
        for g in order:
            for o in sorted(g, key=lambda o: (prio(o), o["due"] or far, o["so"])):
                seq += 1
                cum += o["minutes"]
                rows.append({"machine": m, "seq": seq,
                            "cum_hours": round(cum / 60, 1), "order": o})
        summary.append({"machine": m, "cap": cap, "refs": len(groups), "sos": seq,
                        "minutes": cum, "ref_names": ", ".join(g[0]["ref"] for g in order)})
    return rows, summary


def export_table(plan_rows, skipped, headers):
    out_headers = [h for h in headers if h not in EXTRA_COLS] + EXTRA_COLS
    rows = []
    for p in plan_rows:
        d = dict(p["order"]["row"])
        d.update({"Machine": machine_label(p["machine"]), "Seq": p["seq"],
                  "Plan Minutes": p["order"]["minutes"], "Cum Hours": p["cum_hours"],
                  "_cust": p["order"]["customer"]})
        rows.append(d)
    for o in skipped:
        d = dict(o["row"])
        d.update({"Machine": o["skip"], "Seq": "",
                 "Plan Minutes": "", "Cum Hours": "", "_cust": o["customer"]})
        rows.append(d)
    return out_headers, rows


def write_table(path, headers, rows, tint=None, matrix=None):
    """Save the plan.  tint(customer) -> '#rrggbb' colours each row; matrix adds a summary sheet."""
    if path.lower().endswith(".xlsx"):
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill
        wb = Workbook()
        ws = wb.active
        ws.title = "PFL PLAN"
        ws.append(headers)
        for c in ws[1]:
            c.font = Font(bold=True)
        for r in rows:
            ws.append([r.get(h, "") for h in headers])
        if tint:
            for n, r in enumerate(rows, start=2):
                colour = tint(r.get("_cust", ""))
                if colour:
                    fill = PatternFill(
                        "solid", start_color=colour[1:], end_color=colour[1:])
                    for c in ws[n]:
                        c.fill = fill
        for i, h in enumerate(headers, 1):
            width = max([len(str(h))] + [len(str(r.get(h, "")))
                        for r in rows[:200]])
            ws.column_dimensions[ws.cell(
                1, i).column_letter].width = min(width + 2, 45)
        ws.freeze_panes = "A2"
        if matrix:
            ws2 = wb.create_sheet("Hours by customer")
            ws2.append(matrix[0])
            for c in ws2[1]:
                c.font = Font(bold=True)
            for r in matrix[1]:
                ws2.append(r)
            ws2.column_dimensions["A"].width = 32
            ws2.freeze_panes = "B2"
        wb.save(path)
    else:
        with open(path, "w", newline="", encoding="utf-8-sig") as fh:
            w = csv.DictWriter(fh, fieldnames=headers, extrasaction="ignore")
            w.writeheader()
            w.writerows(rows)


# ------------------------------------------------------------------ GUI ----
try:
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
    from tkinter import font as tkfont
except ImportError:      # logic above still works without Tk
    tk = None

# ---- look & feel
INK, MUTED, BG, CARD, LINE = "#1F2A44", "#6B7690", "#F3F5F9", "#FFFFFF", "#DDE3EE"
ACCENT, GOOD, HEAD = "#2F6FED", "#1BA672", "#1F2A44"
NO_CUST, NO_CUST_COLOUR = "(no customer)", "#9AA3B2"
PALETTE = ["#4E79A7", "#F28E2B", "#59A14F", "#E15759", "#B07AA1", "#76B7B2", "#EDC948",
           "#9C755F", "#FF9DA7", "#6A5ACD", "#8CD17D", "#A0CBE8", "#FFBE7D", "#D37295",
           "#B6992D", "#499894", "#79706E", "#FF9D9A", "#86BCB6", "#D4A6C8"]


def _rgb(c):
    return tuple(int(c[i:i + 2], 16) for i in (1, 3, 5))


def blend(c, other="#FFFFFF", t=0.8):
    """Mix colour c with another colour; t is the share of the other colour."""
    return "#%02x%02x%02x" % tuple(round(a * (1 - t) + b * t)
                                   for a, b in zip(_rgb(c), _rgb(other)))


def text_on(c):
    r, g, b = _rgb(c)
    return "#111827" if 0.299 * r + 0.587 * g + 0.114 * b > 150 else "#FFFFFF"


def make_palette(names):
    """One stable colour per customer (sorted by name)."""
    import colorsys
    out = {}
    for i, n in enumerate(sorted(x for x in names if x != NO_CUST)):
        if i < len(PALETTE):
            out[n] = PALETTE[i]
        else:
            r, g, b = colorsys.hsv_to_rgb((i * 0.61803) % 1, 0.55, 0.85)
            out[n] = "#%02x%02x%02x" % (
                int(r * 255), int(g * 255), int(b * 255))
    out[NO_CUST] = NO_CUST_COLOUR
    return out


def plural(n, word):
    return f"{n} {word}" if n == 1 else f"{n} {word}s"


def nice_step(maxv, ticks=5):
    import math
    raw = max(maxv, 0.001) / ticks
    p = 10 ** math.floor(math.log10(raw))
    for m in (1, 2, 2.5, 5, 10):
        if raw <= m * p:
            return m * p
    return 10 * p


if tk:
    FORM_HEADERS = ["New S/O Number", "Order Type", "Quantity", "NOC", "REFFERANCE", "CUSTOMER",
                    "DELIVERY DATE TO Rotary", "Colours", "Fixed Machine", "Minute for full job"]

    class Flow(tk.Frame):
        """Frame that wraps its children (the customer chips) onto several lines."""

        def __init__(self, parent, **kw):
            super().__init__(parent, **kw)
            self.items = []
            self.bind("<Configure>", lambda e: self.relayout())

        def clear(self):
            for w in self.items:
                w.destroy()
            self.items = []

        def add(self, w):
            self.items.append(w)

        def relayout(self):
            width = max(self.winfo_width(), 200)
            x = y = rowh = 0
            for w in self.items:
                w.update_idletasks()
                cw, ch = w.winfo_reqwidth(), w.winfo_reqheight()
                if x and x + cw > width:
                    x, y, rowh = 0, y + rowh + 6, 0
                w.place(x=x, y=y)
                x += cw + 6
                rowh = max(rowh, ch)
            self.configure(height=y + rowh + 2)

    class ChartCanvas(tk.Canvas):
        """Canvas that redraws itself when resized and shows hover tooltips."""

        def __init__(self, parent, draw, **kw):
            super().__init__(parent, highlightthickness=0, bg=CARD, **kw)
            self.draw_fn, self.hits, self._tip, self._job = draw, [], None, None
            self.bind("<Configure>", lambda e: self.later())
            self.bind("<Motion>", self._motion)
            self.bind("<Leave>", lambda e: self._hide())
            self.bind("<Unmap>", lambda e: self._hide())
            self.bind("<MouseWheel>", self._wheel)
            self.bind("<Button-4>", lambda e: self.yview_scroll(-2, "units"))
            self.bind("<Button-5>", lambda e: self.yview_scroll(2, "units"))

        def _wheel(self, e):
            self.yview_scroll(-1 if e.delta > 0 else 1, "units")

        def later(self):
            if self._job:
                self.after_cancel(self._job)
            self._job = self.after(50, self.redraw)

        def redraw(self):
            self._job = None
            self._hide()
            self.delete("all")
            self.hits = []
            self.draw_fn(self)

        def hit(self, x1, y1, x2, y2, text):
            self.hits.append((x1, y1, x2, y2, text))

        def _motion(self, e):
            x, y = self.canvasx(e.x), self.canvasy(e.y)
            for x1, y1, x2, y2, t in reversed(self.hits):
                if x1 <= x <= x2 and y1 <= y <= y2:
                    self._show(e, t)
                    return
            self._hide()

        def _show(self, e, text):
            if self._tip is None:
                self._tip = tk.Toplevel(self)
                self._tip.wm_overrideredirect(True)
                self._tip.attributes("-topmost", True)
                self._tip_lbl = tk.Label(self._tip, justify="left", bg="#111827", fg="white",
                                         padx=9, pady=6, font=("TkDefaultFont", 9))
                self._tip_lbl.pack()
            self._tip_lbl.configure(text=text)
            self._tip.geometry(f"+{e.x_root + 14}+{e.y_root + 16}")

        def _hide(self):
            if self._tip is not None:
                self._tip.destroy()
                self._tip = None

    class App(tk.Tk):
        def __init__(self):
            super().__init__()
            self.title("PFL Work-Plan Scheduler")
            self.geometry("1380x880")
            self.minsize(1120, 720)
            self.configure(bg=BG)
            try:
                self.machines = load_machines()
            except Exception as e:
                messagebox.showerror("Clingo problem", str(e))
                self.destroy()
                raise SystemExit
            self.headers, self.orders = list(FORM_HEADERS), []
            self.plan_rows, self.summary, self.skipped, self.queue = [], [], [], None
            self.colours = {NO_CUST: NO_CUST_COLOUR}
            self.tagmap = {}
            self.cust_filter, self.sel_machine = None, "ALL"
            self.search = tk.StringVar()
            self.plan_machine = tk.StringVar(value="All machines")
            self.zoom = tk.DoubleVar(value=1.0)
            self.limit = tk.IntVar(value=DEFAULT_LIMIT)
            self._fonts()
            self._styles()
            self._build()
            self.bind("<Control-o>", lambda e: self.import_file())
            self.bind("<F5>", lambda e: self.run())
            self.search.trace_add("write", lambda *a: self.fill_tables())
            self.plan_machine.trace_add("write", lambda *a: self.fill_tables())
            self.refresh_all()

        # ---------------------------------------------------- fonts & styles
        def _fonts(self):
            fams = set(tkfont.families())
            base = next((f for f in ("Segoe UI", "Helvetica Neue", "Calibri", "DejaVu Sans", "Arial")
                         if f in fams), "TkDefaultFont")
            mk = lambda size, w="normal": tkfont.Font(
                family=base, size=size, weight=w)
            self.F = {"body": mk(10), "bold": mk(10, "bold"), "small": mk(9), "smallb": mk(9, "bold"),
                      "h1": mk(17, "bold"), "h2": mk(11, "bold"), "kpi": mk(20, "bold"),
                      "tiny": mk(8)}

        def _styles(self):
            st = ttk.Style(self)
            st.theme_use("clam")
            F = self.F
            st.configure(".", font=F["body"], background=BG)
            st.configure("Treeview", rowheight=26, font=F["body"], background=CARD,
                         fieldbackground=CARD, borderwidth=0, foreground=INK)
            st.configure("Treeview.Heading", font=F["bold"], background="#E8ECF4", foreground=INK,
                         relief="flat", padding=(8, 6))
            st.map("Treeview.Heading", background=[("active", "#D9E0EE")])
            st.map("Treeview", background=[
                   ("selected", ACCENT)], foreground=[("selected", "white")])
            st.configure("TNotebook", background=BG,
                         borderwidth=0, tabmargins=(0, 0, 0, 0))
            st.configure("TNotebook.Tab", font=F["bold"], padding=(18, 8), background="#E3E8F2",
                         foreground=MUTED, borderwidth=0)
            st.map("TNotebook.Tab", background=[
                   ("selected", CARD)], foreground=[("selected", ACCENT)])
            st.configure("TCombobox", padding=4, fieldbackground=CARD)
            st.map("TCombobox", fieldbackground=[
                   ("readonly", CARD)], background=[("readonly", CARD)])
            st.configure("TEntry", padding=5, fieldbackground=CARD)
            st.configure("Vertical.TScrollbar", background="#C9D1E1",
                         troughcolor=BG, borderwidth=0)
            st.configure("Horizontal.TScrollbar",
                         background="#C9D1E1", troughcolor=BG, borderwidth=0)
            st.configure("Busy.Horizontal.TProgressbar", background=GOOD, troughcolor="#DDE3EE",
                         borderwidth=0, thickness=6)

        def _btn(self, parent, text, cmd, bg, fg="white", **kw):
            hover = blend(bg, "#FFFFFF", 0.18)
            b = tk.Button(parent, text=text, command=cmd, bg=bg, fg=fg, activebackground=hover,
                          activeforeground=fg, relief="flat", bd=0, padx=16, pady=7, cursor="hand2",
                          font=self.F["bold"], **kw)
            b.bind("<Enter>", lambda e: b.configure(bg=hover))
            b.bind("<Leave>", lambda e: b.configure(bg=bg))
            return b

        # --------------------------------------------------------- layout
        def _build(self):
            self.columnconfigure(0, weight=1)
            self.rowconfigure(4, weight=1)
            # header
            head = tk.Frame(self, bg=HEAD)
            head.grid(row=0, column=0, sticky="ew")
            head.columnconfigure(1, weight=1)
            tk.Label(head, text="PFL Work-Plan Scheduler", bg=HEAD, fg="white",
                     font=self.F["h1"]).grid(row=0, column=0, sticky="w", padx=(20, 8), pady=(12, 0))
            tk.Label(head, text="Rotary printing machines  -  planned with Clingo (ASP)", bg=HEAD,
                     fg="#9FB0D3", font=self.F["small"]).grid(row=1, column=0, sticky="w", padx=20,
                                                              pady=(0, 12))
            bar = tk.Frame(head, bg=HEAD)
            bar.grid(row=0, column=1, rowspan=2, sticky="e", padx=16)
            self._btn(bar, "Import CSV / XLSX", self.import_file,
                      "#33426A").pack(side="left", padx=4)
            self._btn(bar, "+  Add order", self.add_dialog,
                      "#33426A").pack(side="left", padx=4)
            tk.Label(bar, text="Time limit (s)", bg=HEAD, fg="#9FB0D3",
                     font=self.F["small"]).pack(side="left", padx=(16, 4))
            tk.Spinbox(bar, from_=1, to=600, width=4, textvariable=self.limit, relief="flat",
                       font=self.F["body"]).pack(side="left", padx=(0, 12))
            self.btn_run = self._btn(
                bar, "\u25B6  Generate work plan", self.run, GOOD)
            self.btn_run.pack(side="left", padx=4)
            self._btn(bar, "Export plan", self.export_plan,
                      ACCENT).pack(side="left", padx=4)

            # KPI cards
            kp = tk.Frame(self, bg=BG)
            kp.grid(row=1, column=0, sticky="ew", padx=16, pady=(14, 6))
            self.kpi = {}
            specs = [("orders", "Orders loaded", ACCENT), ("plan", "Orders to plan", GOOD),
                     ("cust", "Customers", "#B07AA1"), ("hours",
                                                        "Planned hours", "#F28E2B"),
                     ("mach", "Machines in use", "#E15759")]
            for i, (key, cap, col) in enumerate(specs):
                kp.columnconfigure(i, weight=1, uniform="k")
                card = tk.Frame(
                    kp, bg=CARD, highlightbackground=LINE, highlightthickness=1)
                card.grid(row=0, column=i, sticky="ew", padx=5)
                tk.Frame(card, bg=col, width=5).pack(side="left", fill="y")
                inner = tk.Frame(card, bg=CARD)
                inner.pack(side="left", padx=14, pady=8)
                self.kpi[key] = tk.Label(
                    inner, text="0", bg=CARD, fg=INK, font=self.F["kpi"])
                self.kpi[key].pack(anchor="w")
                tk.Label(inner, text=cap, bg=CARD, fg=MUTED,
                         font=self.F["small"]).pack(anchor="w")

            # customer legend / filter
            lg = tk.Frame(self, bg=BG)
            lg.grid(row=2, column=0, sticky="ew", padx=21, pady=(2, 6))
            lg.columnconfigure(1, weight=1)
            tk.Label(lg, text="CUSTOMERS", bg=BG, fg=MUTED, font=self.F["smallb"]).grid(
                row=0, column=0, sticky="nw", pady=(4, 0), padx=(0, 10))
            self.legend = Flow(lg, bg=BG, height=26)
            self.legend.grid(row=0, column=1, sticky="ew")
            tk.Label(lg, text="Click a customer to filter everything", bg=BG, fg=MUTED,
                     font=self.F["tiny"]).grid(row=1, column=1, sticky="w")

            # tabs
            self.nb = ttk.Notebook(self)
            self.nb.grid(row=4, column=0, sticky="nsew", padx=16, pady=(4, 0))
            self.tab_orders, self.tab_plan = self._tab(
                "Orders"), self._tab("Work plan")
            self.tab_charts, self.tab_time = self._tab(
                "Machine charts"), self._tab("Timeline")
            self.tab_skip = self._tab("Not planned")
            self._build_orders()
            self._build_plan()
            self._build_charts()
            self._build_timeline()
            self._build_skip()

            # status bar
            sb = tk.Frame(self, bg=BG)
            sb.grid(row=5, column=0, sticky="ew", padx=18, pady=6)
            sb.columnconfigure(0, weight=1)
            self.status = tk.StringVar(
                value="Import your order sheet (CSV / XLSX) or add orders, then press Generate work plan.")
            tk.Label(sb, textvariable=self.status, bg=BG, fg=MUTED, font=self.F["body"],
                     anchor="w").grid(row=0, column=0, sticky="ew")
            self.busy = ttk.Progressbar(sb, mode="indeterminate", length=160,
                                        style="Busy.Horizontal.TProgressbar")

        def _tab(self, text):
            f = tk.Frame(self.nb, bg=CARD)
            self.nb.add(f, text=text)
            return f

        def _toolbar(self, parent, with_search=True):
            tb = tk.Frame(parent, bg=CARD)
            tb.pack(fill="x", padx=12, pady=(10, 6))
            if with_search:
                tk.Label(tb, text="Search", bg=CARD, fg=MUTED,
                         font=self.F["small"]).pack(side="left")
                ttk.Entry(tb, textvariable=self.search, width=28).pack(
                    side="left", padx=(6, 12))
            return tb

        def _table(self, parent, cols, widths, anchors=None):
            wrap = tk.Frame(parent, bg=CARD)
            wrap.pack(fill="both", expand=True, padx=12, pady=(0, 12))
            t = ttk.Treeview(wrap, columns=cols,
                             show="headings", selectmode="extended")
            for c, w in zip(cols, widths):
                t.heading(c, text=c, command=lambda c=c,
                          t=t: self.sort_tree(t, c))
                t.column(c, width=w, anchor=(
                    anchors or {}).get(c, "w"), minwidth=40)
            vs = ttk.Scrollbar(wrap, command=t.yview)
            hs = ttk.Scrollbar(wrap, orient="horizontal", command=t.xview)
            t.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
            wrap.rowconfigure(0, weight=1)
            wrap.columnconfigure(0, weight=1)
            t.grid(row=0, column=0, sticky="nsew")
            vs.grid(row=0, column=1, sticky="ns")
            hs.grid(row=1, column=0, sticky="ew")
            return t

        def sort_tree(self, tree, col, reverse=False):
            def key(item):
                n = num(item[0])
                return (0, n, "") if n is not None else (1, 0, str(item[0]).lower())
            items = sorted(((tree.set(k, col), k) for k in tree.get_children("")),
                           key=key, reverse=reverse)
            for i, (_, k) in enumerate(items):
                tree.move(k, "", i)
            tree.heading(col, command=lambda: self.sort_tree(
                tree, col, not reverse))

        def _build_orders(self):
            tb = self._toolbar(self.tab_orders)
            self._btn(tb, "Delete selected", self.delete_selected,
                      "#E15759").pack(side="left", padx=4)
            self._btn(tb, "Clear all", self.clear_all,
                      "#79706E").pack(side="left", padx=4)
            self._btn(tb, "Export ASP facts", self.export_facts,
                      "#33426A").pack(side="right")
            cols = ("SO", "Type", "Qty", "NOC", "Reference", "Customer", "Delivery", "Colours",
                    "Fixed", "Min", "Status")
            self.tree = self._table(self.tab_orders, cols,
                                    (100, 150, 70, 50, 300,
                                     200, 95, 65, 60, 60, 110),
                                    {"Qty": "e", "NOC": "center", "Colours": "center", "Min": "e"})

        def _build_plan(self):
            tb = self._toolbar(self.tab_plan)
            tk.Label(tb, text="Machine", bg=CARD, fg=MUTED,
                     font=self.F["small"]).pack(side="left")
            ttk.Combobox(tb, textvariable=self.plan_machine, state="readonly", width=14,
                         values=["All machines"] +
                         [machine_label(m) for m in self.machines]
                         ).pack(side="left", padx=6)
            cols = ("Machine", "Seq", "SO", "Type", "Qty", "NOC", "Reference", "Customer",
                    "Delivery", "Min", "Cum hrs")
            self.res = self._table(self.tab_plan, cols,
                                   (80, 50, 100, 150, 70, 50,
                                    300, 200, 95, 60, 70),
                                   {"Seq": "center", "Qty": "e", "NOC": "center", "Min": "e",
                                    "Cum hrs": "e"})

        def _build_skip(self):
            self.skip = self._table(self.tab_skip, ("SO", "Reference", "Customer", "Reason"),
                                    (120, 420, 260, 140))

        def _build_charts(self):
            t = self.tab_charts
            self.cards_frame = tk.Frame(t, bg=CARD)
            self.cards_frame.pack(fill="x", padx=12, pady=(12, 6))
            self.cards = {}
            for i, key in enumerate(["ALL"] + list(self.machines)):
                self.cards_frame.columnconfigure(i, weight=1, uniform="card")
                cv = tk.Canvas(self.cards_frame, height=104,
                               highlightthickness=0, bg=CARD, cursor="hand2")
                cv.grid(row=0, column=i, sticky="ew", padx=4)
                cv.bind("<Button-1>", lambda e, k=key: self.select_machine(k))
                cv.bind("<Configure>", lambda e: self.draw_cards())
                self.cards[key] = cv
            body = tk.Frame(t, bg=CARD)
            body.pack(fill="both", expand=True, padx=12, pady=(4, 12))
            body.columnconfigure((0, 1), weight=1, uniform="ch")
            body.rowconfigure(0, weight=1)
            self.cv_cust = self._scroll_canvas(
                body, 0, self.draw_customer_chart)
            self.cv_ref = self._scroll_canvas(
                body, 1, self.draw_reference_chart)

        def _scroll_canvas(self, parent, col, draw):
            box = tk.Frame(parent, bg=CARD,
                           highlightbackground=LINE, highlightthickness=1)
            box.grid(row=0, column=col, sticky="nsew", padx=4)
            box.rowconfigure(0, weight=1)
            box.columnconfigure(0, weight=1)
            cv = ChartCanvas(box, draw)
            sb = ttk.Scrollbar(box, command=cv.yview)
            cv.configure(yscrollcommand=sb.set)
            cv.grid(row=0, column=0, sticky="nsew")
            sb.grid(row=0, column=1, sticky="ns")
            return cv

        def _build_timeline(self):
            tb = tk.Frame(self.tab_time, bg=CARD)
            tb.pack(fill="x", padx=12, pady=(10, 4))
            tk.Label(tb, text="Each block is one sales order, coloured by customer.  Hover for details.",
                     bg=CARD, fg=MUTED, font=self.F["small"]).pack(side="left")
            ttk.Scale(tb, from_=1, to=8, variable=self.zoom, length=160,
                      command=lambda v: self.cv_time.later()).pack(side="right", padx=(6, 0))
            tk.Label(tb, text="Zoom", bg=CARD, fg=MUTED,
                     font=self.F["small"]).pack(side="right")
            box = tk.Frame(self.tab_time, bg=CARD,
                           highlightbackground=LINE, highlightthickness=1)
            box.pack(fill="both", expand=True, padx=12, pady=(0, 12))
            box.rowconfigure(0, weight=1)
            box.columnconfigure(0, weight=1)
            self.cv_time = ChartCanvas(box, self.draw_timeline)
            vs = ttk.Scrollbar(box, command=self.cv_time.yview)
            hs = ttk.Scrollbar(box, orient="horizontal",
                               command=self.cv_time.xview)
            self.cv_time.configure(yscrollcommand=vs.set,
                                   xscrollcommand=hs.set)
            self.cv_time.grid(row=0, column=0, sticky="nsew")
            vs.grid(row=0, column=1, sticky="ns")
            hs.grid(row=1, column=0, sticky="ew")

        # ------------------------------------------------- data helpers
        @staticmethod
        def cust_of(o):
            return o["customer"] or NO_CUST

        def colour_of(self, o_or_name):
            name = o_or_name if isinstance(
                o_or_name, str) else self.cust_of(o_or_name)
            return self.colours.get(name, NO_CUST_COLOUR)

        def tag_of(self, name):
            return self.tagmap.get(name, "c_x")

        def view_plan(self):
            return [p for p in self.plan_rows
                    if self.cust_filter in (None, self.cust_of(p["order"]))]

        def matches(self, o):
            s = self.search.get().strip().lower()
            if self.cust_filter not in (None, self.cust_of(o)):
                return False
            return not s or s in f"{o['so']} {o['ref']} {o['customer']} {o['otype']}".lower()

        # ------------------------------------------------ refreshing
        def refresh_all(self):
            names = {self.cust_of(o) for o in self.orders}
            self.colours = make_palette(names)
            self.tagmap = {n: f"c_{i}" for i,
                           n in enumerate(sorted(self.colours))}
            if self.cust_filter and self.cust_filter not in names:
                self.cust_filter = None
            for name in self.colours:
                col = self.colours[name]
                tag = self.tag_of(name)
                for t in (self.tree, self.res, self.skip):
                    t.tag_configure(
                        tag, background=blend(col, "#FFFFFF", 0.78))
            self.draw_legend()
            self.fill_tables()
            self.update_kpis()
            self.redraw_charts()

        def draw_legend(self):
            self.legend.clear()
            counts = {}
            for o in self.orders:
                counts[self.cust_of(o)] = counts.get(self.cust_of(o), 0) + 1
            if not counts:
                hint = tk.Label(self.legend, text="Customers appear here once orders are loaded.",
                                bg=BG, fg=MUTED, font=self.F["small"])
                self.legend.add(hint)
                self.legend.relayout()
                return
            for name in sorted(counts, key=lambda n: (n == NO_CUST, n)):
                col = self.colours[name]
                on = self.cust_filter == name
                dim = self.cust_filter is not None and not on
                bg = blend(col, "#FFFFFF", 0.6) if dim else col
                lab = tk.Label(self.legend, text=f"{name}   {counts[name]}", bg=bg,
                               fg=text_on(bg), font=self.F["smallb"], padx=11, pady=4, cursor="hand2",
                               highlightthickness=2 if on else 0, highlightbackground=INK)
                lab.bind("<Button-1>", lambda e,
                         n=name: self.toggle_customer(n))
                self.legend.add(lab)
            if self.cust_filter:
                clear = tk.Label(self.legend, text="x  show all", bg=BG, fg=ACCENT, cursor="hand2",
                                 font=self.F["smallb"], padx=8, pady=4)
                clear.bind(
                    "<Button-1>", lambda e: self.toggle_customer(self.cust_filter))
                self.legend.add(clear)
            self.legend.relayout()

        def toggle_customer(self, name):
            self.cust_filter = None if self.cust_filter == name else name
            self.draw_legend()
            self.fill_tables()
            self.update_kpis()
            self.redraw_charts()

        def update_kpis(self):
            n = len(self.orders)
            to_plan = sum(1 for o in self.orders if not o["skip"])
            hrs = sum(p["order"]["minutes"] for p in self.plan_rows) / 60
            self.kpi["orders"].configure(text=str(n))
            self.kpi["plan"].configure(text=str(to_plan))
            self.kpi["cust"].configure(
                text=str(len({self.cust_of(o) for o in self.orders})))
            self.kpi["hours"].configure(
                text=f"{hrs:,.0f} h" if self.plan_rows else "-")
            self.kpi["mach"].configure(text=(f"{sum(1 for s in self.summary if s['sos'])} / "
                                             f"{len(self.machines)}") if self.plan_rows else "-")

        def fill_tables(self):
            self.tree.delete(*self.tree.get_children())
            shown = 0
            for i, o in enumerate(self.orders):
                if not self.matches(o):
                    continue
                shown += 1
                self.tree.insert("", "end", iid=str(i), tags=(self.tag_of(self.cust_of(o)),), values=(
                    o["so"], o["otype"], o["qty"], o["noc"], o["ref"], o["customer"], o["due_txt"],
                    o["colours_raw"] or f"({DEFAULT_COLOURS})", o["fixed_raw"], o["minutes"],
                    o["skip"] or "to plan"))
            self.res.delete(*self.res.get_children())
            want = self.plan_machine.get()
            for i, p in enumerate(self.plan_rows):
                o = p["order"]
                if not self.matches(o):
                    continue
                if want != "All machines" and machine_label(p["machine"]) != want:
                    continue
                self.res.insert("", "end", iid=f"p{i}", tags=(self.tag_of(self.cust_of(o)),), values=(
                    machine_label(
                        p["machine"]), p["seq"], o["so"], o["otype"], o["qty"], o["noc"],
                    o["ref"], o["customer"], o["due_txt"], o["minutes"], p["cum_hours"]))
            self.skip.delete(*self.skip.get_children())
            for o in self.skipped:
                if self.cust_filter in (None, self.cust_of(o)):
                    self.skip.insert("", "end", tags=(self.tag_of(self.cust_of(o)),),
                                     values=(o["so"], o["ref"], o["customer"], o["skip"]))
            if not self.plan_rows:
                n = sum(1 for o in self.orders if not o["skip"])
                self.status.set(f"{len(self.orders)} orders loaded - {n} to plan, "
                                f"{len(self.orders) - n} not planned (HOLD / woven / bulk ...)."
                                if self.orders else self.status.get())

        # ---------------------------------------------------- order editing
        def set_table(self, headers, rows):
            self.headers = headers
            self.orders = [make_order(r) for r in rows]
            self.plan_rows, self.summary, self.skipped = [], [], []
            self.refresh_all()

        def delete_selected(self):
            idx = sorted((int(i) for i in self.tree.selection()), reverse=True)
            if not idx:
                messagebox.showinfo(
                    "Delete", "Select one or more orders first.")
                return
            for i in idx:
                del self.orders[i]
            self.plan_rows, self.summary, self.skipped = [], [], []
            self.refresh_all()

        def clear_all(self):
            if self.orders and not messagebox.askyesno("Clear all", "Remove all orders and the plan?"):
                return
            self.orders.clear()
            self.plan_rows, self.summary, self.skipped = [], [], []
            self.cust_filter = None
            self.refresh_all()
            self.status.set("Cleared.")

        def import_file(self):
            path = filedialog.askopenfilename(filetypes=[("Order sheet", "*.csv *.xlsx *.xlsm"),
                                                         ("All files", "*.*")])
            if not path:
                return
            try:
                sheet = None
                if path.lower().endswith((".xlsx", ".xlsm")):
                    names = xlsx_sheets(path)
                    if len(names) > 1:
                        sheet = self.pick_sheet(names)
                        if not sheet:
                            return
                self.set_table(*read_table(path, sheet))
                self.nb.select(self.tab_orders)
            except Exception as e:
                messagebox.showerror("Import failed", str(e))

        def pick_sheet(self, names):
            win = tk.Toplevel(self)
            win.title("Choose sheet")
            win.transient(self)
            win.configure(bg=CARD)
            win.geometry(f"+{self.winfo_x() + 480}+{self.winfo_y() + 250}")
            tk.Label(win, text="This workbook has several sheets.\nWhich one holds the orders?",
                     bg=CARD, fg=INK, font=self.F["body"], justify="left").pack(padx=20, pady=(16, 8))
            v = tk.StringVar(value=names[0])
            ttk.Combobox(win, textvariable=v, values=names,
                         state="readonly", width=34).pack(padx=20)
            res = {"v": None}

            def ok():
                res["v"] = v.get()
                win.destroy()
            self._btn(win, "Import this sheet", ok, ACCENT).pack(pady=16)
            win.grab_set()
            self.wait_window(win)
            return res["v"]

        def add_dialog(self):
            win = tk.Toplevel(self)
            win.title("Add an order")
            win.transient(self)
            win.configure(bg=CARD)
            win.geometry(f"+{self.winfo_x() + 380}+{self.winfo_y() + 130}")
            v = {k: tk.StringVar() for k in
                 ("so", "otype", "qty", "noc", "ref", "customer", "due", "col", "fixed", "mins")}
            v["otype"].set("NORMAL")
            custs = sorted({o["customer"]
                           for o in self.orders if o["customer"]})
            fields = [("S/O number", "so", None), ("Order type", "otype", list(PRIORITY)),
                      ("Reference", "ref", None), ("Customer", "customer", custs),
                      ("Quantity", "qty", None), ("NOC (changes)", "noc", None),
                      ("Delivery to rotary (YYYY-MM-DD)", "due", None),
                      ("Colours (blank = 2)", "col", None),
                      ("Fixed machine", "fixed", [
                       ""] + [machine_label(m) for m in self.machines]),
                      ("Minutes for full job (optional)", "mins", None)]
            for i, (lab, key, vals) in enumerate(fields):
                tk.Label(win, text=lab, bg=CARD, fg=MUTED, font=self.F["small"]).grid(
                    row=i, column=0, sticky="w", padx=(20, 10), pady=4)
                if vals is None:
                    w = ttk.Entry(win, textvariable=v[key], width=34)
                else:
                    w = ttk.Combobox(win, textvariable=v[key], values=vals, width=32,
                                     state="readonly" if key in ("otype", "fixed") else "normal")
                w.grid(row=i, column=1, sticky="ew", padx=(0, 20), pady=4)
            msg = tk.Label(win, text="", bg=CARD,
                           fg=GOOD, font=self.F["small"])
            msg.grid(row=len(fields), column=0,
                     columnspan=2, sticky="w", padx=20)

            def add():
                x = {k: s.get().strip() for k, s in v.items()}
                if not x["so"] or not x["ref"]:
                    messagebox.showerror(
                        "Input", "S/O number and Reference are required.", parent=win)
                    return
                row = {"New S/O Number": x["so"], "Order Type": x["otype"], "Quantity": x["qty"],
                       "NOC": x["noc"], "REFFERANCE": x["ref"], "CUSTOMER": x["customer"],
                       "DELIVERY DATE TO Rotary": x["due"], "Colours": x["col"],
                       "Fixed Machine": x["fixed"], "Minute for full job": x["mins"]}
                for k in row:
                    if k not in self.headers:
                        self.headers.append(k)
                self.orders.append(make_order(row))
                self.plan_rows, self.summary, self.skipped = [], [], []
                self.refresh_all()
                msg.configure(
                    text=f"Added {x['so']}.  You can add the next one.")
                v["so"].set("")
            bt = tk.Frame(win, bg=CARD)
            bt.grid(row=len(fields) + 1, column=0, columnspan=2, pady=14)
            self._btn(bt, "Add order", add, GOOD).pack(side="left", padx=6)
            self._btn(bt, "Close", win.destroy, "#79706E").pack(
                side="left", padx=6)

        def export_facts(self):
            errs, planned, refs = prepare(self.orders, self.machines)
            if errs:
                messagebox.showerror("Please fix first", "\n".join(errs[:15]))
                return
            path = filedialog.asksaveasfilename(defaultextension=".lp", initialfile="orders.lp",
                                                filetypes=[("ASP facts", "*.lp")])
            if path:
                with open(path, "w", encoding="utf-8") as fh:
                    fh.write("% generated by pfl_app.py - run: "
                             "clingo pfl_schedule_fast.lp orders.lp --heuristic=Domain\n")
                    fh.write(make_facts(planned, refs, self.machines))

        # ------------------------------------------------------ solving
        def run(self):
            if not self.orders:
                messagebox.showinfo(
                    "No data", "Add or import some orders first.")
                return
            errs, planned, refs = prepare(self.orders, self.machines)
            if errs:
                messagebox.showerror("Please fix first", "\n".join(errs[:15]) +
                                     ("\n..." if len(errs) > 15 else ""))
                return
            if not planned:
                messagebox.showinfo("Nothing to plan",
                                    "All orders are on hold / woven / bulk.")
                return
            self.btn_run.configure(state="disabled")
            self.status.set("Clingo is planning ...")
            self.busy.grid(row=0, column=1, padx=(12, 0))
            self.busy.start(12)
            self.queue = queue.Queue()
            limit = max(1, self.limit.get())
            t0 = time.time()

            def work():
                try:
                    out = solve(planned, refs, self.machines, limit)
                    self.queue.put(("ok", planned, out, time.time() - t0))
                except Exception as e:
                    self.queue.put(("err", planned, str(e), 0))

            threading.Thread(target=work, daemon=True).start()
            self.after(150, self._poll)

        def _poll(self):
            try:
                kind, planned, out, secs = self.queue.get_nowait()
            except queue.Empty:
                self.after(150, self._poll)
                return
            self.busy.stop()
            self.busy.grid_remove()
            self.btn_run.configure(state="normal")
            if kind == "err":
                self.status.set("Clingo reported an error.")
                messagebox.showerror("Clingo error", out)
                return
            if out is None:
                self.status.set("No valid plan exists (unsatisfiable).")
                messagebox.showwarning("Unsatisfiable", "No assignment satisfies all constraints "
                                       "(check Colours / Fixed machine values).")
                return
            self.show(planned, out, secs)

        def show(self, planned, out, secs=0.0):
            self.plan_rows, self.summary = build_plan(
                planned, out["assign"], self.machines)
            self.skipped = [o for o in self.orders if o["skip"]]
            self.sel_machine = "ALL"
            self.fill_tables()
            self.update_kpis()
            self.redraw_charts()
            flag = "optimal" if out["optimal"] else "balanced"
            self.status.set(f"Plan ready in {secs:.1f} s ({flag}): {len(self.plan_rows)} orders on "
                            f"{sum(1 for s in self.summary if s['sos'])} machines, "
                            f"{len(self.skipped)} not planned.")
            self.nb.select(self.tab_charts)

        # ------------------------------------------------------- charts
        def select_machine(self, key):
            self.sel_machine = key
            self.draw_cards()
            self.cv_cust.later()
            self.cv_ref.later()

        def redraw_charts(self):
            self.draw_cards()
            self.cv_cust.later()
            self.cv_ref.later()
            self.cv_time.later()

        def machine_title(self):
            return "all machines" if self.sel_machine == "ALL" else machine_label(self.sel_machine)

        def draw_cards(self):
            view = self.view_plan()
            hrs = {m: 0.0 for m in self.machines}
            cust = {m: {} for m in self.machines}
            cnt = {m: [0, set()] for m in self.machines}
            for p in view:
                m, o = p["machine"], p["order"]
                hrs[m] += o["minutes"] / 60
                c = self.cust_of(o)
                cust[m][c] = cust[m].get(c, 0) + o["minutes"] / 60
                cnt[m][0] += 1
                cnt[m][1].add(o["ref_key"])
            top = max(max(hrs.values(), default=0), 0.1)
            F = self.F
            for key, cv in self.cards.items():
                cv.delete("all")
                w = max(cv.winfo_width(), 120)
                on = key == self.sel_machine
                cv.create_rectangle(1, 1, w - 2, 102, fill="#EAF1FF" if on else "#F7F9FC",
                                    outline=ACCENT if on else LINE, width=2 if on else 1)
                if key == "ALL":
                    name, sub = "All machines", ""
                    h, n, r = sum(hrs.values()), len(view), len(
                        {p["order"]["ref_key"] for p in view})
                    stack = {}
                    for m in self.machines:
                        for c, v in cust[m].items():
                            stack[c] = stack.get(c, 0) + v
                    full = max(h, 0.1)
                else:
                    name, sub = machine_label(
                        key), f"{self.machines[key]}-colour"
                    h, n, r = hrs[key], cnt[key][0], len(cnt[key][1])
                    stack, full = cust[key], top
                cv.create_text(12, 16, text=name, anchor="w",
                               font=F["bold"], fill=INK)
                cv.create_text(w - 12, 16, text=sub, anchor="e",
                               font=F["small"], fill=MUTED)
                cv.create_text(12, 42, text=f"{h:,.1f} h" if self.plan_rows else "-", anchor="w",
                               font=F["h2"], fill=ACCENT if on else INK)
                cv.create_text(12, 62, text=f"{plural(r, 'ref')}  -  {plural(n, 'SO')}" if self.plan_rows else "no plan yet",
                               anchor="w", font=F["small"], fill=MUTED)
                bw = w - 24
                cv.create_rectangle(12, 78, 12 + bw, 88,
                                    fill="#E3E8F2", outline="")
                x = 12
                for c, v in sorted(stack.items(), key=lambda kv: -kv[1]):
                    seg = bw * v / full if key != "ALL" else bw * v / full
                    cv.create_rectangle(x, 78, x + seg, 88,
                                        fill=self.colour_of(c), outline="")
                    x += seg

        @staticmethod
        def fit_text(font, text, maxw):
            if font.measure(text) <= maxw:
                return text
            while text and font.measure(text + "\u2026") > maxw:
                text = text[:-1]
            return text + "\u2026"

        def hbars(self, cv, title, subtitle, rows, empty):
            F = self.F
            w = max(cv.winfo_width(), 420)
            cv.create_text(16, 20, text=title, anchor="w",
                           font=F["h2"], fill=INK)
            cv.create_text(16, 40, text=subtitle, anchor="w",
                           font=F["small"], fill=MUTED)
            if not rows:
                cv.create_text(w / 2, 150, text=empty,
                               font=F["body"], fill=MUTED)
                cv.configure(scrollregion=(0, 0, w, 300))
                return
            label_w = min(
                240, max(110, max(F["body"].measure(r["label"]) for r in rows) + 12))
            left, right, top, rowh, barh = 16 + label_w, w - 84, 82, 42, 22
            maxv = max(r["total"] for r in rows)
            step = nice_step(maxv)
            import math
            axis = max(step, math.ceil(maxv / step) * step)
            scale = (right - left) / axis
            h = top + rowh * len(rows) + 16
            k = 0.0
            while k <= axis + 1e-9:
                x = left + k * scale
                cv.create_line(x, top - 12, x, h - 10, fill="#E6EAF2")
                cv.create_text(
                    x, top - 20, text=f"{k:g} h", font=F["tiny"], fill=MUTED)
                k += step
            for i, r in enumerate(rows):
                y = top + i * rowh
                cv.create_text(16, y + 8, anchor="w", font=F["body"], fill=INK,
                               text=self.fit_text(F["body"], r["label"], label_w - 8))
                if r.get("sub"):
                    cv.create_text(16, y + 24, anchor="w",
                                   font=F["tiny"], fill=MUTED, text=r["sub"])
                x = left
                for colour, hrs_, tip in r["segments"]:
                    wd = max(hrs_ * scale, 1.5)
                    cv.create_rectangle(
                        x, y, x + wd, y + barh, fill=colour, outline="white")
                    cv.hit(x, y, x + wd, y + barh, tip)
                    x += wd
                cv.create_text(x + 8, y + barh / 2, text=f"{r['total']:.1f} h", anchor="w",
                               font=F["smallb"], fill=INK)
            cv.configure(scrollregion=(0, 0, w, h))

        def draw_customer_chart(self, cv):
            view = self.view_plan()
            sel = self.sel_machine
            rows = []
            if sel == "ALL":
                for m in self.machines:
                    per = {}
                    for p in view:
                        if p["machine"] == m:
                            c = self.cust_of(p["order"])
                            d = per.setdefault(c, [0, 0])
                            d[0] += p["order"]["minutes"] / 60
                            d[1] += 1
                    if not per:
                        continue
                    segs = [(self.colour_of(c), v[0], f"{machine_label(m)}  -  {c}\n{v[0]:.1f} h  -  {plural(v[1], 'SO')}")
                            for c, v in sorted(per.items(), key=lambda kv: -kv[1][0])]
                    rows.append({"label": machine_label(m), "sub": f"{self.machines[m]}-colour",
                                 "segments": segs, "total": sum(s[1] for s in segs)})
                title, sub = "Customer-wise hours", "every machine, stacked by customer"
            else:
                per = {}
                for p in view:
                    if p["machine"] == sel:
                        c = self.cust_of(p["order"])
                        d = per.setdefault(c, [0, 0, set()])
                        d[0] += p["order"]["minutes"] / 60
                        d[1] += 1
                        d[2].add(p["order"]["ref_key"])
                for c, v in sorted(per.items(), key=lambda kv: -kv[1][0]):
                    rows.append({"label": c, "sub": f"{plural(v[1], 'SO')}  -  {plural(len(v[2]), 'ref')}",
                                 "segments": [(self.colour_of(c), v[0],
                                               f"{c}\n{v[0]:.1f} h  -  {plural(v[1], 'SO')}")],
                                 "total": v[0]})
                title, sub = f"Customer-wise hours - {self.machine_title()}", "hours of work per customer"
            self.hbars(cv, title, sub, rows,
                       "Generate a work plan to see this chart.")

        def draw_reference_chart(self, cv):
            view = self.view_plan()
            sel = self.sel_machine
            groups = {}
            for p in view:
                if sel != "ALL" and p["machine"] != sel:
                    continue
                o = p["order"]
                g = groups.setdefault((p["machine"], o["ref_key"]), {
                                      "ref": o["ref"], "c": {}, "n": 0})
                c = self.cust_of(o)
                d = g["c"].setdefault(c, [0, 0])
                d[0] += o["minutes"] / 60
                d[1] += 1
                g["n"] += 1
            ordered = sorted(groups.items(), key=lambda kv: -
                             sum(v[0] for v in kv[1]["c"].values()))
            limit = 25 if sel == "ALL" else len(ordered)
            rows = []
            for (m, _), g in ordered[:limit]:
                segs = [(self.colour_of(c), v[0],
                         f"{g['ref']}\n{machine_label(m)}  -  {c}\n{v[0]:.1f} h  -  {plural(v[1], 'SO')}")
                        for c, v in sorted(g["c"].items(), key=lambda kv: -kv[1][0])]
                sub = plural(g["n"], "SO") + \
                    (f"  -  {machine_label(m)}" if sel == "ALL" else "")
                rows.append({"label": g["ref"], "sub": sub, "segments": segs,
                             "total": sum(s[1] for s in segs)})
            if sel == "ALL":
                title, sub = "Reference-wise hours - top 25", "longest references across all machines"
            else:
                title, sub = (f"Reference-wise hours - {self.machine_title()}",
                              f"{len(ordered)} references, stacked by customer")
            self.hbars(cv, title, sub, rows,
                       "Generate a work plan to see this chart.")

        def draw_timeline(self, cv):
            F = self.F
            w = max(cv.winfo_width(), 700)
            if not self.plan_rows:
                cv.create_text(w / 2, 160, text="Generate a work plan to see the machine timeline.",
                               font=F["body"], fill=MUTED)
                cv.configure(scrollregion=(0, 0, w, 300))
                return
            by = {m: [] for m in self.machines}
            for p in self.plan_rows:
                by[p["machine"]].append(p)
            totals = {m: sum(p["order"]["minutes"]
                             for p in by[m]) / 60 for m in by}
            maxh = max(*totals.values(), 1.0)
            left, pad, top, rowh, barh = 118, 60, 56, 76, 34
            ph = (w - left - pad) / maxh * self.zoom.get()
            width = max(w, left + maxh * ph + pad)
            height = top + rowh * len(by) + 30
            step = next((s for s in (1, 2, 4, 8, 12, 24, 48,
                        72, 168, 336) if s * ph >= 78), 336)
            k = 0
            while k <= maxh + step:
                x = left + k * ph
                cv.create_line(x, top - 14, x, height - 16, fill="#E6EAF2")
                cv.create_text(x, top - 26, text=f"{k:g} h" if k < 24 or step < 24 else f"{k:g} h  ({k / 24:g} d)",
                               font=F["tiny"], fill=MUTED)
                k += step
            for i, (m, rows) in enumerate(by.items()):
                y = top + i * rowh
                if i % 2 == 0:
                    cv.create_rectangle(
                        0, y - 8, width, y + rowh - 8, fill="#F8FAFD", outline="")
                cv.create_text(14, y + 6, text=machine_label(m),
                               anchor="w", font=F["bold"], fill=INK)
                cv.create_text(14, y + 22, text=f"{self.machines[m]}-colour", anchor="w",
                               font=F["tiny"], fill=MUTED)
                cv.create_text(14, y + 36, text=f"{totals[m]:.1f} h", anchor="w", font=F["smallb"],
                               fill=ACCENT)
                if not rows:
                    cv.create_text(left + 6, y + barh / 2, text="idle", anchor="w", font=F["small"],
                                   fill=MUTED)
                    continue
                t = 0.0
                grp_start, grp_ref, grp_text = left, None, ""
                for p in rows:
                    o = p["order"]
                    x1 = left + t / 60 * ph
                    t += o["minutes"]
                    x2 = left + t / 60 * ph
                    base = self.colour_of(o)
                    dim = self.cust_filter not in (None, self.cust_of(o))
                    fill = blend(base, "#FFFFFF", 0.82) if dim else base
                    cv.create_rectangle(x1, y, x2, y + barh,
                                        fill=fill, outline="white")
                    if x2 - x1 > 46 and not dim:
                        cv.create_text((x1 + x2) / 2, y + barh / 2, text=self.fit_text(F["tiny"], o["so"], x2 - x1 - 6),
                                       font=F["tiny"], fill=text_on(fill))
                    cv.hit(x1, y, x2, y + barh,
                           f"{o['so']}   ({o['otype'] or 'NORMAL'})\n{o['ref']}\n{self.cust_of(o)}\n"
                           f"{o['minutes']} min  ({o['minutes'] / 60:.1f} h)\nDue: {o['due_txt'] or '-'}")
                    if o["ref_key"] != grp_ref:
                        if grp_ref is not None:
                            self._ref_label(cv, grp_start, x1,
                                            y + barh + 4, grp_text)
                        grp_start, grp_ref, grp_text = x1, o["ref_key"], o["ref"]
                self._ref_label(cv, grp_start, left + t /
                                60 * ph, y + barh + 4, grp_text)
            cv.configure(scrollregion=(0, 0, width, height))

        def _ref_label(self, cv, x1, x2, y, text):
            cv.create_line(x1 + 1, y, x2 - 1, y, fill="#B7C0D4", width=2)
            if x2 - x1 > 50:
                cv.create_text(x1 + 2, y + 9, text=self.fit_text(self.F["tiny"], text, x2 - x1 - 4),
                               anchor="w", font=self.F["tiny"], fill=MUTED)

        # ------------------------------------------------------- export
        def export_plan(self):
            if not self.plan_rows:
                messagebox.showinfo("Nothing to export",
                                    "Generate a work plan first.")
                return
            path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="PFL_work_plan.xlsx",
                                                filetypes=[("Excel (coloured by customer)", "*.xlsx"),
                                                           ("CSV", "*.csv")])
            if not path:
                return
            try:
                heads, rows = export_table(
                    self.plan_rows, self.skipped, self.headers)
                matrix = self.customer_matrix()
                write_table(path, heads, rows,
                            tint=lambda c: blend(self.colours.get(
                                c or NO_CUST, NO_CUST_COLOUR), "#FFFFFF", 0.78),
                            matrix=matrix)
                self.status.set(f"Saved {path}")
            except ImportError:
                messagebox.showerror(
                    "Excel export", "pip install openpyxl  - or save as CSV.")
            except PermissionError:
                messagebox.showerror(
                    "Export", "Cannot write the file - is it open in Excel?")

        def customer_matrix(self):
            ms = list(self.machines)
            heads = ["Customer"] + \
                [machine_label(m) for m in ms] + ["Total hours"]
            data = {}
            for p in self.plan_rows:
                c = self.cust_of(p["order"])
                data.setdefault(c, {m: 0.0 for m in ms})[
                    p["machine"]] += p["order"]["minutes"] / 60
            rows = []
            for c in sorted(data, key=lambda n: (n == NO_CUST, n)):
                rows.append([c] + [round(data[c][m], 1)
                            for m in ms] + [round(sum(data[c].values()), 1)])
            return heads, rows


if __name__ == "__main__":
    if tk is None:
        raise SystemExit("Tkinter is not installed in this Python.")
    try:                                   # crisp text on high-DPI Windows screens
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    App().mainloop()  # pylint: disable=possibly-used-before-assignment
